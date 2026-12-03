/**
 * Reconcilia Enterprise Capability-Link Gateway (Cloudflare Worker Template)
 * Validates HMAC-SHA256 expiring download capability tokens before proxying R2 artifacts.
 */
const SECURITY_HEADERS = {
  "Cache-Control": "private, no-store",
  "X-Content-Type-Options": "nosniff",
  "Referrer-Policy": "no-referrer",
  "X-Frame-Options": "DENY",
  "Content-Security-Policy": "default-src 'none'",
  "Strict-Transport-Security": "max-age=31536000; includeSubDomains",
};

function respondText(body, status) {
  return new Response(body, {
    status,
    headers: {
      "Content-Type": "text/plain; charset=utf-8",
      ...SECURITY_HEADERS,
    },
  });
}

function isSafeObjectKey(rawKey) {
  if (!rawKey || rawKey.length > 256) return false;
  if (rawKey.includes("%") || rawKey.includes("\\") || rawKey.includes("..")) return false;
  if (rawKey.startsWith("/") || rawKey.endsWith("/")) return false;
  return /^[A-Za-z0-9._-]+(\/[A-Za-z0-9._-]+)*$/.test(rawKey);
}

export default {
  async fetch(request, env) {
    if (!env || typeof env.CAPABILITY_HMAC_SECRET !== "string" || env.CAPABILITY_HMAC_SECRET.length < 32) {
      return respondText("Capability secret misconfigured", 503);
    }
    if (!env.RELEASE_BUCKET || typeof env.RELEASE_BUCKET.get !== "function") {
      return respondText("Release bucket unavailable", 503);
    }

    const url = new URL(request.url);
    if (request.method !== "GET" && request.method !== "HEAD") {
      return respondText("Method Not Allowed", 405);
    }

    const token = url.searchParams.get("cap") || "";
    const expStr = url.searchParams.get("exp") || "";
    const objectKey = url.pathname.replace(/^\/+/, "");

    if (!objectKey || !token || !expStr) {
      return respondText("Missing capability parameters", 403);
    }
    if (!isSafeObjectKey(objectKey)) {
      return respondText("Invalid object path", 403);
    }
    if (!/^\d{1,12}$/.test(expStr)) {
      return respondText("Invalid capability expiry", 403);
    }

    const exp = Number(expStr);
    const nowSec = Math.floor(Date.now() / 1000);
    if (!Number.isSafeInteger(exp) || exp < nowSec) {
      return respondText("Capability token expired", 403);
    }

    const keyData = new TextEncoder().encode(env.CAPABILITY_HMAC_SECRET);
    const cryptoKey = await crypto.subtle.importKey(
      "raw",
      keyData,
      { name: "HMAC", hash: "SHA-256" },
      false,
      ["verify"]
    );

    const payload = new TextEncoder().encode(`${objectKey}:${exp}`);
    const sigBytes = hexToBytes(token);
    if (!sigBytes) {
      return respondText("Invalid token encoding", 403);
    }

    const valid = await crypto.subtle.verify("HMAC", cryptoKey, sigBytes, payload);
    if (!valid) {
      return respondText("Forbidden", 403);
    }

    if (env.REVOKED_TOKENS && typeof env.REVOKED_TOKENS.get === "function") {
      const revoked = await env.REVOKED_TOKENS.get(token.toLowerCase());
      if (revoked) {
        return respondText("Capability token revoked", 403);
      }
    }

    const obj = await env.RELEASE_BUCKET.get(objectKey);
    if (!obj) {
      return respondText("Not Found", 404);
    }

    return new Response(request.method === "HEAD" ? null : obj.body, {
      status: 200,
      headers: {
        "Content-Type": obj.httpMetadata?.contentType || "application/octet-stream",
        ...SECURITY_HEADERS,
      },
    });
  },
};

function hexToBytes(hex) {
  if (!/^[0-9a-f]{64}$/i.test(hex)) return null;
  const out = new Uint8Array(32);
  for (let i = 0; i < 32; i++) {
    out[i] = parseInt(hex.slice(i * 2, i * 2 + 2), 16);
  }
  return out;
}
