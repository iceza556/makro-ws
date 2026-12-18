# makro-ws

- Libraries are self-hosted in `vendor/` (no Tailwind Play CDN). After any change to `index.html` that adds or changes Tailwind classes, rebuild the CSS and commit it with the change:
  `npx tailwindcss@3.4.17 -i vendor/tailwind.src.css -o vendor/tailwind.css --minify`
- Never modify the source Excel file in Teams. Never commit real prices.
