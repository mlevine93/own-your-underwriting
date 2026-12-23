// Every profile in the homepage's hidden sameAs list must also be a link a visitor can see.
import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";

const html = fs.readFileSync(new URL("../index.html", import.meta.url), "utf8");

test("sameAs profiles match visible links", () => {
  const data = JSON.parse(html.match(/<script type="application\/ld\+json">([\s\S]*?)<\/script>/)[1]);
  const body = html.slice(html.indexOf("<body")).replace(/<!--[\s\S]*?-->/g, "");
  assert.ok(data.creator.sameAs.length > 0);
  for (const url of data.creator.sameAs) assert.ok(body.includes(`<a href="${url}"`), `${url} is hidden only`);
});
