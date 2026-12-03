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
