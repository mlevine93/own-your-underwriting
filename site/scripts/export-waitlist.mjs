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

const q = (v) => `"${String(v ?? '').replace(/"/g, '""')}"`;
console.log('name,email,company,role,joined_at');
for (const r of rows.sort((a, b) => a.joined_at.localeCompare(b.joined_at))) {
  console.log([r.name, r.email, r.company, r.role, r.joined_at].map(q).join(','));
}
