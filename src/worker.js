// Cloudflare Worker for craigmutoko.co.uk
// - Sends every other hostname (craigmutoko.co.uk, craigmutoko.com, www.craigmutoko.com) to www.craigmutoko.co.uk
// - Handles the contact form at /api/contact, sending email through Microsoft Graph
// - Serves the static site and adds security headers to every response
//
// Contact form settings (Workers > craigmutoko > Settings > Variables and Secrets):
//   GRAPH_TENANT_ID      (secret)  Entra ID tenant ID
//   GRAPH_CLIENT_ID      (secret)  App registration client ID
//   GRAPH_CLIENT_SECRET  (secret)  App registration client secret
//   GRAPH_SENDER         (text)    Mailbox the form sends from, e.g. hello@craigmutoko.co.uk
//   CONTACT_TO           (text)    Where enquiries go, e.g. hello@craigmutoko.co.uk
// Until all five are set, the form stays hidden and visitors see the email button instead.

const CANONICAL_HOST = 'www.craigmutoko.co.uk';

const SECURITY_HEADERS = {
  'Content-Security-Policy': [
    "default-src 'self'",
    "script-src 'self' https://static.cloudflareinsights.com",
    "connect-src 'self' https://cloudflareinsights.com",
    "style-src 'self' 'unsafe-inline'",
    "img-src 'self' data:",
    "font-src 'self'",
    "object-src 'none'",
    "base-uri 'self'",
    "form-action 'self'",
    "frame-ancestors 'none'",
    'upgrade-insecure-requests',
  ].join('; '),
  'X-Frame-Options': 'DENY',
  'X-Content-Type-Options': 'nosniff',
  'Referrer-Policy': 'strict-origin-when-cross-origin',
  'Permissions-Policy': 'camera=(), microphone=(), geolocation=(), payment=(), usb=()',
  'Cross-Origin-Opener-Policy': 'same-origin',
};

function withHeaders(response) {
  const r = new Response(response.body, response);
  for (const [k, v] of Object.entries(SECURITY_HEADERS)) r.headers.set(k, v);
  return r;
}

function json(obj, status = 200) {
  return new Response(JSON.stringify(obj), {
    status,
    headers: { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' },
  });
}

function formEnabled(env) {
  return Boolean(env.GRAPH_TENANT_ID && env.GRAPH_CLIENT_ID && env.GRAPH_CLIENT_SECRET && env.GRAPH_SENDER && env.CONTACT_TO);
}

function esc(s) {
  return String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

async function graphToken(env) {
  const body = new URLSearchParams({
    client_id: env.GRAPH_CLIENT_ID,
    client_secret: env.GRAPH_CLIENT_SECRET,
    scope: 'https://graph.microsoft.com/.default',
    grant_type: 'client_credentials',
  });
  const r = await fetch(`https://login.microsoftonline.com/${env.GRAPH_TENANT_ID}/oauth2/v2.0/token`, { method: 'POST', body });
  if (!r.ok) throw new Error('token ' + r.status);
  return (await r.json()).access_token;
}

async function handleContact(request, env) {
  if (request.method === 'GET') return json({ enabled: formEnabled(env) });
  if (request.method !== 'POST') return json({ error: 'Method not allowed' }, 405);
  if (!formEnabled(env)) return json({ error: 'The form isn’t available right now. Please email hello@craigmutoko.co.uk.' }, 503);

  const origin = request.headers.get('origin');
  if (origin && new URL(origin).hostname !== CANONICAL_HOST) return json({ error: 'Bad origin' }, 403);

  let d;
  try { d = await request.json(); } catch { return json({ error: 'Invalid request' }, 400); }

  // Honeypot: real visitors never fill this in.
  if (d.website) return json({ ok: true });

  const name = String(d.name || '').trim().slice(0, 100);
  const email = String(d.email || '').trim().slice(0, 200);
  const company = String(d.company || '').trim().slice(0, 150);
  const message = String(d.message || '').trim().slice(0, 5000);
  const page = String(d.page || '').trim().slice(0, 100);
  if (!name || !message || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    return json({ error: 'Please add your name, a valid email address and a message.' }, 400);
  }

  const html = `<p><b>Name:</b> ${esc(name)}<br><b>Email:</b> ${esc(email)}<br><b>Company:</b> ${esc(company || '-')}<br><b>Page:</b> ${esc(page || '-')}</p><p>${esc(message).replace(/\n/g, '<br>')}</p>`;
  try {
    const token = await graphToken(env);
    const r = await fetch(`https://graph.microsoft.com/v1.0/users/${encodeURIComponent(env.GRAPH_SENDER)}/sendMail`, {
      method: 'POST',
      headers: { authorization: `Bearer ${token}`, 'content-type': 'application/json' },
      body: JSON.stringify({
        message: {
          subject: `Website enquiry from ${name}${company ? ` (${company})` : ''}`,
          body: { contentType: 'HTML', content: html },
          toRecipients: [{ emailAddress: { address: env.CONTACT_TO } }],
          replyTo: [{ emailAddress: { address: email, name } }],
        },
        saveToSentItems: false,
      }),
    });
    if (!r.ok) throw new Error('sendMail ' + r.status);
  } catch (err) {
    console.error('contact form', err.message);
    return json({ error: 'Something went wrong. Please email hello@craigmutoko.co.uk instead.' }, 502);
  }
  return json({ ok: true });
}

export default {
  async fetch(request, env) {
    const url = new URL(request.url);

    if (url.hostname !== CANONICAL_HOST && !url.hostname.endsWith('.workers.dev')) {
      url.hostname = CANONICAL_HOST;
      url.protocol = 'https:';
      url.port = '';
      return Response.redirect(url.toString(), 301);
    }

    if (url.pathname === '/api/contact') {
      return withHeaders(await handleContact(request, env));
    }

    return withHeaders(await env.ASSETS.fetch(request));
  },
};
