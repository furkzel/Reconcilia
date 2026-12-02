# Reconcilia Portal & Capability-Link Worker Template

The `portal/` directory contains a zero-dependency bilingual (`tr-TR` / `en-US`) static portal, plus an optional Cloudflare Worker capability-link template (`worker.js`).

- Never deploy or publish customer workbooks or internal telemetry here; Reconcilia applications never phone home.
- Store `CAPABILITY_HMAC_SECRET` exclusively as a Wrangler secret.
