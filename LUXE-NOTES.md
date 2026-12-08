# Souqify-bh · Luxe redesign notes

New files (presentation only, no backend/API/checkout logic):
- luxe.css       – full storefront theme + animation system (index.html)
- luxe.js        – motion engine (live watch, intro, tilt, cursor, add-to-cart flight, etc.)
- luxe-lite.css  – palette/typography/chrome for about, deals, gifts, policy pages

Edited: index.html (intro, new hero, marquee, "why us" row, footer clock, Arabic/English
strings, links to luxe.css / luxe.js). Other content pages only gained a <link> to luxe-lite.css.
Replaced: backend-Code.gs with your latest backend, unchanged (keys/passwords as you provided).
admin.html, track.html, giveaway-bahrain.html, products.json, settings.json: untouched.

To roll back the look: remove the luxe.css <link> and luxe.js <script> from index.html.
