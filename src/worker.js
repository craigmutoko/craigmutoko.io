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
//   HUBSPOT_TOKEN        (secret)  Optional. HubSpot private app token with crm.objects.contacts.write.
//                                  When set, every enquiry is also added to HubSpot as a contact with a note.
// The form shows when email (all five Graph settings) or HubSpot is configured; otherwise it stays hidden.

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

function emailEnabled(env) {
  return Boolean(env.GRAPH_TENANT_ID && env.GRAPH_CLIENT_ID && env.GRAPH_CLIENT_SECRET && env.GRAPH_SENDER && env.CONTACT_TO);
}

function formEnabled(env) {
  return emailEnabled(env) || Boolean(env.HUBSPOT_TOKEN);
}

// Create or update the contact in HubSpot and attach the message as a note.
async function recordInHubSpot(env, { name, email, company, message, page }) {
  const hs = (path, body, method = 'POST') => fetch('https://api.hubapi.com' + path, {
    method,
    headers: { authorization: `Bearer ${env.HUBSPOT_TOKEN}`, 'content-type': 'application/json' },
    body: JSON.stringify(body),
  });
  const [firstname, ...rest] = name.split(/\s+/);
  const r = await hs('/crm/v3/objects/contacts/batch/upsert', {
    inputs: [{ idProperty: 'email', id: email, properties: { email, firstname, lastname: rest.join(' '), company, lifecyclestage: 'lead', hs_lead_status: 'NEW' } }],
  });
  if (!r.ok) throw new Error('hubspot contact ' + r.status);
  const contactId = (await r.json()).results?.[0]?.id;
  if (!contactId) return;
  const n = await hs('/crm/v3/objects/notes', {
    properties: { hs_timestamp: new Date().toISOString(), hs_note_body: `<p><b>Website enquiry</b> (${esc(page || 'site')})</p><p>${esc(message).replace(/\n/g, '<br>')}</p>` },
    associations: [{ to: { id: contactId }, types: [{ associationCategory: 'HUBSPOT_DEFINED', associationTypeId: 202 }] }],
  });
  if (!n.ok) throw new Error('hubspot note ' + n.status);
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

  let hubspotOk = false;
  if (env.HUBSPOT_TOKEN) {
    try { await recordInHubSpot(env, { name, email, company, message, page }); hubspotOk = true; }
    catch (err) { console.error('contact form hubspot', err.message); }
  }
  if (!emailEnabled(env)) {
    return hubspotOk ? json({ ok: true }) : json({ error: 'Something went wrong. Please email hello@craigmutoko.co.uk instead.' }, 502);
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
    console.error('contact form email', err.message);
    if (!hubspotOk) return json({ error: 'Something went wrong. Please email hello@craigmutoko.co.uk instead.' }, 502);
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
