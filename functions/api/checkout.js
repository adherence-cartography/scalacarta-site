// Scala Carta Foundation · donation checkout (Cloudflare Pages Function)
// POST /api/checkout  { "tier": "supporter" | "contributor" | "patron" }
//   -> { "url": "<Stripe Checkout URL>" }
//
// Runs on the Foundation's own site and Stripe account. The secret key is a
// Pages secret on the scalacarta-site project, set by the Foundation:
//   npx wrangler pages secret put STRIPE_SECRET_KEY --project-name=scalacarta-site
// Only the donation prices below can be charged, and the return URLs are built
// here from the request's own origin, so callers cannot redirect donors elsewhere.

const DONATION_PRICES = {
  supporter:   'price_1TyZIlDCONQBAuS4pQHhAL4P', // $100
  contributor: 'price_1TyZJrDCONQBAuS4qd2kKsJ0', // $500
  patron:      'price_1TyZL4DCONQBAuS4zEFvrBG6', // $2,500
};

// Where a gift is directed. A donor-designated gift is recorded on the Stripe payment and the receipt,
// so the Foundation can honour it and report on it. Only these values are accepted.
const FUNDS = {
  general:      { label: '', receipt: '' },
  adhere_ghana: {
    label: 'ADHERE-Ghana tablets',
    receipt: ' This gift is designated to the ADHERE-Ghana tablet appeal.',
  },
};

const ALLOWED_ORIGINS = new Set([
  'https://scalacartafoundation.org',
  'https://www.scalacartafoundation.org',
  'https://scalacarta-site.pages.dev',
]);

const RECEIPT_NOTE =
  'Scala Carta Foundation is a 501(c)(3) public charity, EIN 42-3133499. ' +
  'No goods or services are provided in exchange for this contribution.';

function json(body, status) {
  return new Response(JSON.stringify(body), {
    status,
    headers: { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' },
  });
}

export async function onRequestPost({ request, env }) {
  const origin = request.headers.get('Origin') || '';
  const reqOrigin = new URL(request.url).origin;
  const isLocal = /^http:\/\/(localhost|127\.0\.0\.1)(:\d+)?$/.test(reqOrigin);
  if (!(ALLOWED_ORIGINS.has(origin) || (isLocal && origin === reqOrigin))) {
    return json({ error: 'Forbidden' }, 403);
  }
  if (!env.STRIPE_SECRET_KEY) {
    return json({ error: 'Donations are not configured yet.' }, 503);
  }

  let tier = '', fund = 'general';
  try {
    const body = await request.json();
    tier = String(body.tier || '');
    if (body.fund !== undefined) fund = String(body.fund);
  } catch (e) { /* fall through */ }
  const price = Object.prototype.hasOwnProperty.call(DONATION_PRICES, tier) ? DONATION_PRICES[tier] : null;
  if (!price) return json({ error: 'Unknown donation level.' }, 400);
  // Fail closed: a gift the donor meant to designate must never be taken as a general gift.
  if (!Object.prototype.hasOwnProperty.call(FUNDS, fund)) return json({ error: 'Unknown fund.' }, 400);
  const designated = fund !== 'general';

  const params = new URLSearchParams({
    'mode': 'payment',
    'submit_type': 'donate',
    'line_items[0][price]': price,
    'line_items[0][quantity]': '1',
    'success_url': origin + '/?donated=1' + (designated ? '&fund=' + fund : '') + '#donate',
    'cancel_url': origin + '/#donate',
    'metadata[type]': 'donation',
    'metadata[tier]': tier,
    'metadata[fund]': fund,
    'payment_intent_data[description]': 'Donation to Scala Carta Foundation (EIN 42-3133499)' + (designated ? ', designated: ' + FUNDS[fund].label : ''),
    'payment_intent_data[metadata][type]': 'donation',
    'payment_intent_data[metadata][tier]': tier,
    'payment_intent_data[metadata][fund]': fund,
    'custom_text[submit][message]': RECEIPT_NOTE + FUNDS[fund].receipt,
  });

  let resp, session;
  try {
    resp = await fetch('https://api.stripe.com/v1/checkout/sessions', {
      method: 'POST',
      headers: {
        'Authorization': 'Bearer ' + env.STRIPE_SECRET_KEY,
        'Content-Type': 'application/x-www-form-urlencoded',
      },
      body: params.toString(),
    });
    session = await resp.json();
  } catch (e) {
    return json({ error: 'Payment service unavailable. Please try again.' }, 503);
  }
  if (!resp.ok || !session.url) {
    const e = (session && session.error) || {};
    console.error('[checkout] Stripe error:', e.type, e.code, e.message);
    // Stripe's type/code/param plus its message with any key material masked out.
    const safeMsg = String(e.message || '').replace(/(sk|rk|pk)_(live|test)_[A-Za-z0-9*]+/g, '[key]').slice(0, 300);
    return json({ error: 'Checkout could not be started. Please try again or contact us.',
                  stripe: [e.type, e.code, e.param].filter(Boolean).join(' / ') || ('http ' + resp.status),
                  detail: safeMsg }, 400);
  }
  return json({ url: session.url }, 200);
}

export async function onRequest() {
  return new Response('Method Not Allowed', { status: 405, headers: { 'Allow': 'POST' } });
}
