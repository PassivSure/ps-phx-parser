// Run with `npm test` (Node 22.18+ runs TypeScript directly).
import assert from "node:assert/strict";
import { test } from "node:test";
import { refusal } from "../src/gate.ts";

const TOKEN = "parser-token";

function req(path: string, auth?: string, method = "GET"): Request {
  const headers = auth ? { Authorization: auth } : undefined;
  return new Request(`https://phx-parser.passivsure.com${path}`, { method, headers });
}

test("health is open without a token", async () => {
  assert.equal(await refusal(req("/health"), TOKEN), null);
});

test("the token is let through on every endpoint ps-rails calls", async () => {
  for (const [path, method] of [
    ["/parse", "POST"],
    ["/parse/0123abcd", "GET"],
    ["/detect-version", "POST"],
    ["/parse-wufi", "POST"],
    ["/versions", "GET"],
  ]) {
    assert.equal(await refusal(req(path, `Bearer ${TOKEN}`, method), TOKEN), null, path);
  }
  assert.equal(await refusal(req("/parse", `bearer ${TOKEN}`, "POST"), TOKEN), null);
});

test("no token is refused with the service's own 401", async () => {
  const res = await refusal(req("/parse", undefined, "POST"), TOKEN);
  assert.equal(res?.status, 401);
  assert.equal(res?.headers.get("WWW-Authenticate"), "Bearer");
  assert.deepEqual(await res?.json(), { detail: "Missing bearer token" });
});

test("a wrong token, a prefix of the token, or another scheme is refused", async () => {
  for (const auth of ["Bearer nope", "Bearer parser", "Bearer parser-token-x", "Basic parser-token"]) {
    assert.equal((await refusal(req("/parse/abc", auth), TOKEN))?.status, 401, auth);
  }
});

test("scanner paths, the API description and /versions are refused without a token", async () => {
  for (const path of ["/", "/.env", "/openapi.json", "/docs", "/versions", "/health/x"]) {
    assert.equal((await refusal(req(path), TOKEN))?.status, 401, path);
  }
});

test("with no token configured, everything but health is refused", async () => {
  assert.equal((await refusal(req("/parse", "Bearer anything", "POST"), undefined))?.status, 401);
  assert.equal((await refusal(req("/parse", "Bearer anything", "POST"), ""))?.status, 401);
  assert.equal(await refusal(req("/health"), undefined), null);
});
