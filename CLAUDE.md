# makro-ws

- Libraries are self-hosted in `vendor/` (no Tailwind Play CDN). After any change to `index.html` that adds or changes Tailwind classes, rebuild the CSS and commit it with the change:
  `node build-css.js` (also updates the `?v=` on the CSS link in `index.html`, so phones never pair the new page with an old cached CSS; don't run the tailwindcss command on its own)
- Never modify the source Excel file in Teams. Never commit real prices.
