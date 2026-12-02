/**
 * Reconcilia Enterprise Capability-Link Gateway (Cloudflare Worker Template)
 * Validates HMAC-SHA256 expiring download capability tokens before proxying R2 artifacts.
 */
export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    if (request.method !== "GET" && request.method !== "HEAD") {
      return new Response("Method Not Allowed", { status: 405 });
    }

    const token = url.searchParams.get("cap") || "";
    const expStr = url.searchParams.get("exp") || "";
    const objectKey = url.pathname.replace(/^\/+/, "");

    if (!objectKey || !token || !expStr) {
      return new Response("Missing capability parameters", { status: 403 });
    }

    const exp = Number(expStr);
    const nowSec = Math.floor(Date.now() / 1000);
    if (!Number.isFinite(exp) || exp < nowSec) {
      return new Response("Capability token expired", { status: 403 });
    }

    const keyData = new TextEncoder().encode(env.CAPABILITY_HMAC_SECRET || "");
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
      return new Response("Invalid token encoding", { status: 403 });
    }

    const valid = await crypto.subtle.verify("HMAC", cryptoKey, sigBytes, payload);
    if (!valid) {
      return new Response("Forbidden", { status: 403 });
    }

    const obj = await env.RELEASE_BUCKET.get(objectKey);
    if (!obj) {
      return new Response("Not Found", { status: 404 });
    }

    return new Response(obj.body, {
      headers: {
        "Content-Type": obj.httpMetadata?.contentType || "application/octet-stream",
        "Cache-Control": "private, no-store",
        "X-Content-Type-Options": "nosniff",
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
