import test from "node:test";
import assert from "node:assert/strict";
import crypto from "node:crypto";
import worker from "./worker.js";

const SECRET = "reconcilia-enterprise-secret-hmac-key-2026-01";

function signToken(objectKey, exp, secret = SECRET) {
  return crypto.createHmac("sha256", secret).update(`${objectKey}:${exp}`).digest("hex");
}

function makeEnv(overrides = {}) {
  const store = new Map([
    ["Reconcilia_Excel_v2.0.xlsm", { body: "XLSM_BYTES", httpMetadata: { contentType: "application/vnd.ms-excel.sheet.macroEnabled.12" } }],
    ["wheelhouse/reconcilia_studio-2.0.0rc1-py3-none-any.whl", { body: "WHL_BYTES", httpMetadata: { contentType: "application/zip" } }],
  ]);
  return {
    CAPABILITY_HMAC_SECRET: SECRET,
    RELEASE_BUCKET: {
      async get(key) {
        return store.get(key) || null;
      },
    },
    REVOKED_TOKENS: {
      async get() {
        return null;
      },
    },
    ...overrides,
  };
}

test("valid capability token serves GET and HEAD with strict security headers", async () => {
  const exp = Math.floor(Date.now() / 1000) + 300;
  const key = "Reconcilia_Excel_v2.0.xlsm";
  const cap = signToken(key, exp);
  const env = makeEnv();

  const resGet = await worker.fetch(new Request(`https://portal.example/${key}?cap=${cap}&exp=${exp}`), env);
  assert.equal(resGet.status, 200);
  assert.equal(await resGet.text(), "XLSM_BYTES");
  assert.equal(resGet.headers.get("Cache-Control"), "private, no-store");
  assert.equal(resGet.headers.get("X-Content-Type-Options"), "nosniff");
  assert.equal(resGet.headers.get("Referrer-Policy"), "no-referrer");
  assert.equal(resGet.headers.get("X-Frame-Options"), "DENY");
  assert.equal(resGet.headers.get("Content-Security-Policy"), "default-src 'none'");

  const resHead = await worker.fetch(new Request(`https://portal.example/${key}?cap=${cap}&exp=${exp}`, { method: "HEAD" }), env);
  assert.equal(resHead.status, 200);
  assert.equal(await resHead.text(), "");
});

test("missing or weak CAPABILITY_HMAC_SECRET fails closed with 503", async () => {
  const exp = Math.floor(Date.now() / 1000) + 300;
  const cap = signToken("Reconcilia_Excel_v2.0.xlsm", exp);
  const r1 = await worker.fetch(new Request(`https://portal.example/Reconcilia_Excel_v2.0.xlsm?cap=${cap}&exp=${exp}`), makeEnv({ CAPABILITY_HMAC_SECRET: "" }));
  assert.equal(r1.status, 503);

  const r2 = await worker.fetch(new Request(`https://portal.example/Reconcilia_Excel_v2.0.xlsm?cap=${cap}&exp=${exp}`), makeEnv({ CAPABILITY_HMAC_SECRET: "too-short" }));
  assert.equal(r2.status, 503);
});

test("rejects missing params, tampered token, expired token, revoked token, traversal, and non-GET/HEAD methods", async () => {
  const exp = Math.floor(Date.now() / 1000) + 300;
  const key = "Reconcilia_Excel_v2.0.xlsm";
  const cap = signToken(key, exp);
  const env = makeEnv();

  assert.equal((await worker.fetch(new Request(`https://portal.example/${key}?exp=${exp}`), env)).status, 403);
  assert.equal((await worker.fetch(new Request(`https://portal.example/${key}?cap=${"a".repeat(64)}&exp=${exp}`), env)).status, 403);

  const oldExp = Math.floor(Date.now() / 1000) - 10;
  const oldCap = signToken(key, oldExp);
  assert.equal((await worker.fetch(new Request(`https://portal.example/${key}?cap=${oldCap}&exp=${oldExp}`), env)).status, 403);

  const revEnv = makeEnv({
    REVOKED_TOKENS: { async get(t) { return t === cap ? "1" : null; } },
  });
  assert.equal((await worker.fetch(new Request(`https://portal.example/${key}?cap=${cap}&exp=${exp}`), revEnv)).status, 403);

  const travKey = "../secret.txt";
  const travCap = signToken(travKey, exp);
  assert.equal((await worker.fetch(new Request(`https://portal.example/${travKey}?cap=${travCap}&exp=${exp}`), env)).status, 403);

  const pctKey = "wheelhouse/%2e%2e/secret.txt";
  const pctCap = signToken(pctKey, exp);
  assert.equal((await worker.fetch(new Request(`https://portal.example/${pctKey}?cap=${pctCap}&exp=${exp}`), env)).status, 403);

  assert.equal((await worker.fetch(new Request(`https://portal.example/${key}?cap=${cap}&exp=${exp}`, { method: "POST" }), env)).status, 405);
  assert.equal((await worker.fetch(new Request(`https://portal.example/missing.whl?cap=${signToken("missing.whl", exp)}&exp=${exp}`), env)).status, 404);
});
