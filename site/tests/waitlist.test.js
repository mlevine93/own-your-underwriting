import { test } from 'node:test';
import assert from 'node:assert/strict';
import { clean } from '../api/waitlist.js';

test('keeps only the four fields', () => {
  const { entry } = clean({ name: ' Ana ', email: 'Ana@Example.com', company: 'Acme', role: 'Analyst', phone: '555', extra: 'x' });
  assert.deepEqual(entry, { name: 'Ana', email: 'ana@example.com', company: 'Acme', role: 'Analyst' });
});

test('rejects a bad email', () => {
  assert.ok(clean({ name: 'A', email: 'nope', company: 'B', role: 'Analyst' }).error);
});

test('rejects a role not on the list', () => {
  assert.ok(clean({ name: 'A', email: 'a@b.co', company: 'B', role: 'CEO of everything' }).error);
});

test('rejects missing fields and non-objects', () => {
  assert.ok(clean({ email: 'a@b.co', role: 'Analyst' }).error);
  assert.ok(clean(null).error);
});

test('try page: email only, nothing else kept', () => {
  const { entry } = clean({ source: 'try', email: ' Ana@Example.com ', name: 'Ana', file: 'rent roll', units: 48 });
  assert.deepEqual(entry, { email: 'ana@example.com', source: 'try' });
});

test('try page: rejects a bad email', () => {
  assert.ok(clean({ source: 'try', email: 'nope' }).error);
  assert.ok(clean({ source: 'try' }).error);
});

// The handler, with a stand-in for Vercel Blob's put, so the stored file can be checked without the network.
import { makeHandler } from '../api/waitlist.js';

function call(handler, { method = 'POST', body, origin, host = 'ownyourunderwriting.com' } = {}) {
  const res = { code: 0, json: null, headers: {} };
  res.status = (c) => { res.code = c; return res; };
  res.json = (j) => { res.body = j; return res; };
  res.setHeader = (k, v) => { res.headers[k] = v; };
  const headers = { host };
  if (origin) headers.origin = origin;
  return handler({ method, body, headers }, res).then(() => res);
}

function recorder() {
  const calls = [];
  const store = async (path, data, opts) => { calls.push({ path, data: JSON.parse(data), opts }); };
  return { calls, store };
}

const ANA = { name: 'Ana', email: 'Ana@Example.com', company: 'Acme', role: 'Analyst' };

test('handler: a good sign-up is stored once, privately, keyed by the email hash', async () => {
  const r = recorder();
  const res = await call(makeHandler(r.store), { body: ANA, origin: 'https://ownyourunderwriting.com' });
  assert.equal(res.code, 200);
  assert.equal(r.calls.length, 1);
  const { path, data, opts } = r.calls[0];
  assert.match(path, /^waitlist\/[0-9a-f]{32}\.json$/);
  assert.ok(!path.includes('ana'), 'the email never appears in the file name');
  assert.deepEqual(Object.keys(data).sort(), ['company', 'email', 'joined_at', 'name', 'role']);
  assert.equal(data.email, 'ana@example.com');
  assert.deepEqual(opts, { access: 'private', contentType: 'application/json', addRandomSuffix: false, allowOverwrite: true });
});

test('handler: same email twice writes the same file; try page gets its own file', async () => {
  const r = recorder();
  const h = makeHandler(r.store);
  await call(h, { body: ANA });
  await call(h, { body: { ...ANA, email: ' ana@example.com ' } });
  await call(h, { body: JSON.stringify({ source: 'try', email: 'ana@example.com' }) });
  assert.equal(r.calls[0].path, r.calls[1].path);
  assert.equal(r.calls[2].path, r.calls[0].path.replace('.json', '-try.json'));
});

test('handler: refuses other methods, other sites and bad input, and stores nothing', async () => {
  const r = recorder();
  const h = makeHandler(r.store);
  const get = await call(h, { method: 'GET' });
  assert.equal(get.code, 405);
  assert.equal(get.headers.Allow, 'POST');
  assert.equal((await call(h, { body: ANA, origin: 'https://evil.example' })).code, 403);
  assert.equal((await call(h, { body: ANA, origin: 'not a url' })).code, 403);
  assert.equal((await call(h, { body: '{not json' })).code, 400);
  assert.equal((await call(h, { body: { ...ANA, role: 'CEO' } })).code, 400);
  assert.equal(r.calls.length, 0);
});

test('handler: a bot that fills the hidden field is told ok, and nothing is stored', async () => {
  const r = recorder();
  const res = await call(makeHandler(r.store), { body: { ...ANA, website: 'http://spam' } });
  assert.equal(res.code, 200);
  assert.equal(r.calls.length, 0);
});

test('handler: a storage failure is a plain 500 and logs no personal data', async () => {
  const logged = [];
  const orig = console.error;
  console.error = (...a) => logged.push(a.join(' '));
  try {
    const err = Object.assign(new Error('ana@example.com could not be stored'), { name: 'BlobError' });
    const res = await call(makeHandler(async () => { throw err; }), { body: ANA });
    assert.equal(res.code, 500);
    assert.ok(!JSON.stringify(res.body).includes('ana'));
  } finally { console.error = orig; }
  assert.deepEqual(logged, ['waitlist store failed: BlobError']);
});
