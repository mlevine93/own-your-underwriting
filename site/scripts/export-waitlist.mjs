// Download the waitlist as CSV: BLOB_READ_WRITE_TOKEN=... npm run export-waitlist > waitlist.csv
// The token is in the Vercel project's settings (Environment Variables). Keep the CSV off GitHub.
import { list, get } from '@vercel/blob';

const rows = [];
let cursor;
do {
  const page = await list({ prefix: 'waitlist/', cursor });
  for (const b of page.blobs) {
    const r = await get(b.pathname, { access: 'private', useCache: false });
    if (!r) continue;
    rows.push(JSON.parse(await new Response(r.stream).text()));
  }
  cursor = page.hasMore ? page.cursor : undefined;
} while (cursor);

// One row per email. Someone who left their email on the "try it" page and also filled in the
// home page form shows once, with their full details; source lists both.
const byEmail = new Map();
for (const r of rows) {
  const src = r.source || 'home';
  const had = byEmail.get(r.email);
  if (!had) { byEmail.set(r.email, { ...r, source: src }); continue; }
  const full = had.name ? had : r.name ? r : had;
  byEmail.set(r.email, { ...full, source: [...new Set([...had.source.split('+'), src])].sort().join('+'),
    joined_at: had.joined_at < r.joined_at ? had.joined_at : r.joined_at });
}
const q = (v) => `"${String(v ?? '').replace(/"/g, '""')}"`;
console.log('name,email,company,role,source,joined_at');
for (const r of [...byEmail.values()].sort((a, b) => a.joined_at.localeCompare(b.joined_at))) {
  console.log([r.name, r.email, r.company, r.role, r.source, r.joined_at].map(q).join(','));
}
