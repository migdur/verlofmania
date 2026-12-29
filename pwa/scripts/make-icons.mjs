// Kopieert de gebruikte Lucide-iconen (ISC-licentie) naar icons.js, zodat ze offline werken: npm run icons
import { readFileSync, writeFileSync } from "node:fs";

const NAMES = ["backpack", "calendar", "check", "chevron-left", "chevron-right", "ellipsis", "globe", "info", "plus", "refresh-cw",
  "sliders-horizontal", "triangle-alert", "users", "x"];
const inner = (n) => readFileSync(new URL(`../node_modules/lucide-static/icons/${n}.svg`, import.meta.url), "utf8")
  .replace(/^[\s\S]*?<svg[^>]*>|<\/svg>\s*$/g, "").replace(/\s*\n\s*/g, "").replace(/ \/>/g, "/>");
const paths = Object.fromEntries(NAMES.map((n) => [n, inner(n)]));
writeFileSync(new URL("../icons.js", import.meta.url), `// Gegenereerd door scripts/make-icons.mjs uit lucide-static (ISC-licentie, https://lucide.dev). Niet met de hand aanpassen.
const PATHS = ${JSON.stringify(paths, null, 2)};

export const icon = (name) => \`<svg class="i" viewBox="0 0 24 24" aria-hidden="true">\${PATHS[name]}</svg>\`;
`);
console.log(`icons.js: ${NAMES.length} iconen`);
