// POST /api/waitlist — stores one waitlist sign-up in a private Vercel Blob store.
// Home page form: name, email, company, role and the date joined.
// "Try it" page (source: "try"): email and the date joined only.
// No IP address, no user agent, and the request body is never logged.
// One file per email and form (keyed by a hash of the email), so signing up twice
// updates the entry instead of duplicating it, and an email-only sign-up never
// overwrites a full one.
import { put } from '@vercel/blob';
import { createHash } from 'node:crypto';

const ROLES = new Set(['Analyst', 'Associate', 'VP or Director', 'Principal or Owner', 'Asset manager', 'Lender or broker', 'Other']);
const EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

export function clean(body) {
  if (!body || typeof body !== 'object') return { error: 'Bad request.' };
  const s = (v, max) => (typeof v === 'string' ? v.trim().slice(0, max) : '');
  if (body.source === 'try') {
    const email = s(body.email, 254).toLowerCase();
    if (!EMAIL.test(email)) return { error: "That email doesn't look right." };
    return { entry: { email, source: 'try' } };
  }
  const entry = {
    name: s(body.name, 100),
    email: s(body.email, 254).toLowerCase(),
    company: s(body.company, 120),
    role: s(body.role, 40),
  };
  if (!entry.name || !entry.company) return { error: 'Please fill in all four fields.' };
  if (!EMAIL.test(entry.email)) return { error: "That email doesn't look right." };
  if (!ROLES.has(entry.role)) return { error: 'Please pick a role.' };
  return { entry };
}

// `store` is Vercel Blob's put; tests pass a stand-in so nothing goes over the network.
export function makeHandler(store = put) {
  return async function handler(req, res) {
    if (req.method !== 'POST') {
      res.setHeader('Allow', 'POST');
      return res.status(405).json({ error: 'Method not allowed.' });
    }
    // Same-origin only.
    const origin = req.headers.origin;
    if (origin) {
      try {
        if (new URL(origin).host !== req.headers.host) return res.status(403).json({ error: 'Forbidden.' });
      } catch { return res.status(403).json({ error: 'Forbidden.' }); }
    }
    let body = req.body;
    if (typeof body === 'string') { try { body = JSON.parse(body); } catch { body = null; } }
    // Honeypot: bots fill the hidden field. Pretend it worked and store nothing.
    if (body && typeof body.website === 'string' && body.website.trim()) return res.status(200).json({ ok: true });

    const { entry, error } = clean(body);
    if (error) return res.status(400).json({ error });

    const key = createHash('sha256').update(entry.email).digest('hex').slice(0, 32);
    try {
      await store(`waitlist/${key}${entry.source === 'try' ? '-try' : ''}.json`, JSON.stringify({ ...entry, joined_at: new Date().toISOString() }), {
        access: 'private',
        contentType: 'application/json',
        addRandomSuffix: false,
        allowOverwrite: true,
      });
    } catch (e) {
      console.error('waitlist store failed:', e && e.name); // no personal data in logs
      return res.status(500).json({ error: 'Something went wrong on our side. Please try again.' });
    }
    return res.status(200).json({ ok: true });
  };
}

export default makeHandler();
