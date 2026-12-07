# Reconcilia Portal & Capability-Link Worker Template

The `portal/` directory contains a zero-dependency trilingual (`tr` / `en` / `fr`) static website designed for standalone GitHub Pages hosting, plus an optional Cloudflare Worker capability-link template (`worker.js`) that is not required by the GitHub Pages site.

- Never deploy or publish customer workbooks or internal telemetry here; Reconcilia applications never phone home.
- Store `CAPABILITY_HMAC_SECRET` exclusively as a Wrangler secret.
