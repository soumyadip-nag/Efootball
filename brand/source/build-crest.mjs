// Refined Fight Club crest (concept A). Writes final SVGs with all lettering converted to paths.
// usage: node build-crest.mjs <fontsDir> <outDir>
import { writeFileSync, mkdirSync } from "node:fs";
import { join } from "node:path";
import { createRequire } from "node:module";
const require = createRequire(import.meta.url);
const opentype = require("opentype.js");

const [fontsDir, outDir] = process.argv.slice(2);
mkdirSync(outDir, { recursive: true });
const OSWALD = opentype.loadSync(join(fontsDir, "oswald-700.ttf"));
const OSWALD6 = opentype.loadSync(join(fontsDir, "oswald-600.ttf"));
const INTER = opentype.loadSync(join(fontsDir, "inter-600.ttf"));

// Palette (matches the website)
const C = {
  pitch: "#0f3d25", stripe: "#124a2d", deep: "#082419", ink: "#06170f",
  gold: "#ffd60a", goldDark: "#c9a400", goldDeep: "#8f7400", chalk: "#f4f7f2",
};
const r2 = (n) => Math.round(n * 100) / 100;

/** Text → single SVG path, centred on cx, baseline y. tracking in px. */
function textPath(font, str, cx, y, size, tracking = 0, fill = "#000", extra = "", anchor = "middle") {
  const scale = size / font.unitsPerEm;
  const glyphs = font.stringToGlyphs(str);
  let width = 0;
  glyphs.forEach((g, i) => {
    width += g.advanceWidth * scale + (i < glyphs.length - 1 ? tracking : 0);
    if (i < glyphs.length - 1) width += font.getKerningValue(g, glyphs[i + 1]) * scale;
  });
  let x = anchor === "start" ? cx : cx - width / 2;
  const parts = [];
  glyphs.forEach((g, i) => {
    parts.push(g.getPath(x, y, size).toPathData(2));
    x += g.advanceWidth * scale + tracking;
    if (i < glyphs.length - 1) x += font.getKerningValue(g, glyphs[i + 1]) * scale;
  });
  return `<path d="${parts.join("")}" fill="${fill}"${extra}/>`;
}

/** Shield outline, inset by i px. Gently arched top edge, straight sides, curved point. */
function shield(i) {
  const L = 22 + i, R = 218 - i, top = 10 + i, corner = 22 + i * 0.9, tip = 272 - i * 1.45;
  const sideEnd = 138;
  return `M120 ${r2(top)} C${r2(150)} ${r2(top + 10)} ${r2(185)} ${r2(corner + 2)} ${r2(R)} ${r2(corner)} ` +
    `V${sideEnd} C${r2(R)} ${r2(204 - i * 0.4)} ${r2(178 - i * 0.6)} ${r2(244 - i * 0.9)} 120 ${r2(tip)} ` +
    `C${r2(62 + i * 0.6)} ${r2(244 - i * 0.9)} ${r2(L)} ${r2(204 - i * 0.4)} ${r2(L)} ${sideEnd} ` +
    `V${r2(corner)} C${r2(55)} ${r2(corner + 2)} ${r2(90)} ${r2(top + 10)} 120 ${r2(top)} Z`;
}

const star = (cx, cy, R, r) => {
  const pts = [];
  for (let k = 0; k < 10; k++) {
    const a = (-90 + k * 36) * Math.PI / 180, rad = k % 2 ? r : R;
    pts.push(`${r2(cx + rad * Math.cos(a))},${r2(cy + rad * Math.sin(a))}`);
  }
  return `<polygon points="${pts.join(" ")}" fill="${C.gold}"/>`;
};

/** Classic black-and-white football: centre pentagon, 5 rim pentagons (clipped by the outline), seams joining them. */
function football(cx, cy, r, id) {
  const ng = (x, y, rad, rot) => Array.from({ length: 5 }, (_, k) => {
    const a = (rot + 72 * k) * Math.PI / 180; return [x + rad * Math.cos(a), y + rad * Math.sin(a)];
  });
  const pts = (arr) => arr.map((p) => p.map(r2).join(",")).join(" ");
  const inner = ng(cx, cy, r * 0.33, -90);
  const centres = ng(cx, cy, r * 1.02, 90); // rim pentagons sit between the centre pentagon's corners
  const rim = centres.map(([x, y]) => {
    const inward = Math.atan2(cy - y, cx - x) * 180 / Math.PI;
    return `<polygon points="${pts(ng(x, y, r * 0.26, inward))}" fill="${C.ink}"/>`;
  }).join("");
  // seams: from each centre-pentagon corner straight out to the rim
  const seams = inner.map(([x, y], k) => {
    const a = (-90 + 72 * k) * Math.PI / 180;
    return `<line x1="${r2(x)}" y1="${r2(y)}" x2="${r2(cx + r * Math.cos(a))}" y2="${r2(cy + r * Math.sin(a))}" stroke="${C.ink}" stroke-width="${r2(r * 0.055)}"/>`;
  }).join("");
  return `<clipPath id="${id}"><circle cx="${cx}" cy="${cy}" r="${r}"/></clipPath>` +
    `<circle cx="${cx}" cy="${cy}" r="${r}" fill="${C.chalk}"/>` +
    `<g clip-path="url(#${id})">${seams}${rim}<polygon points="${pts(inner)}" fill="${C.ink}"/></g>` +
    `<circle cx="${cx}" cy="${cy}" r="${r}" fill="none" stroke="${C.ink}" stroke-width="${r2(r * 0.075)}"/>`;
}

/** The shield body shared by the full crest and the small mark. */
function shieldBody(p, { fcSize, fcY, starY, showLines = true }) {
  const stripes = [0, 1, 2, 3, 4, 5].map((k) => `<rect x="${22 + k * 33}" y="0" width="16.5" height="290" fill="${C.stripe}"/>`).join("");
  return `
  <defs>
    <clipPath id="${p}-field"><path d="${shield(13)}"/></clipPath>
    <linearGradient id="${p}-shade" x1="0" y1="0" x2="0" y2="1">
      <stop offset="0" stop-color="#ffffff" stop-opacity=".08"/><stop offset=".55" stop-color="#ffffff" stop-opacity="0"/>
      <stop offset="1" stop-color="#000000" stop-opacity=".22"/>
    </linearGradient>
  </defs>
  <path d="${shield(0)}" fill="${C.gold}"/>
  <path d="${shield(0)}" fill="none" stroke="${C.goldDark}" stroke-width="1.5"/>
  <path d="${shield(8)}" fill="${C.ink}"/>
  <g clip-path="url(#${p}-field)">
    <rect width="240" height="290" fill="${C.pitch}"/>${stripes}
    ${showLines ? `<line x1="0" y1="${fcY - 30}" x2="240" y2="${fcY - 30}" stroke="${C.chalk}" stroke-opacity=".28" stroke-width="2.5"/>
    <circle cx="120" cy="${fcY - 30}" r="44" fill="none" stroke="${C.chalk}" stroke-opacity=".28" stroke-width="2.5"/>` : ""}
    <rect width="240" height="290" fill="url(#${p}-shade)"/>
  </g>
  <path d="${shield(13)}" fill="none" stroke="${C.gold}" stroke-opacity=".9" stroke-width="2"/>
  ${starY ? star(120, starY, 11, 4.6) : ""}
  ${textPath(OSWALD, "FC", 123, fcY + 3, fcSize, -1, C.ink, ' opacity=".55"')}
  ${textPath(OSWALD, "FC", 120, fcY, fcSize, -1, C.chalk)}`;
}

// ---------- Full crest ----------
function crest(p = "crest") {
  // Ribbon: straight band with folded tails tucked behind
  const y0 = 176, h = 34, y1 = y0 + h;
  const ribbon = `
  <polygon points="2,${y0 + 10} 30,${y0 + 10} 30,${y1 + 10} 2,${y1 + 10} 13,${y0 + 10 + h / 2}" fill="${C.goldDark}"/>
  <polygon points="238,${y0 + 10} 210,${y0 + 10} 210,${y1 + 10} 238,${y1 + 10} 227,${y0 + 10 + h / 2}" fill="${C.goldDark}"/>
  <polygon points="18,${y1} 30,${y1 + 10} 30,${y1}" fill="${C.goldDeep}"/>
  <polygon points="222,${y1} 210,${y1 + 10} 210,${y1}" fill="${C.goldDeep}"/>
  <rect x="18" y="${y0}" width="204" height="${h}" fill="${C.gold}"/>
  <rect x="18" y="${y0}" width="204" height="2.5" fill="#fff" opacity=".35"/>
  <rect x="18" y="${y1 - 2.5}" width="204" height="2.5" fill="${C.goldDark}"/>
  ${textPath(OSWALD, "FIGHT CLUB", 120, y0 + 26, 24, 3.2, C.ink)}`;
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 240 290" role="img" aria-label="Fight Club">
  <title>Fight Club</title>${shieldBody(p, { fcSize: 92, fcY: 150, starY: 50 })}
  ${ribbon}
  ${football(120, 233, 15, `${p}-ball`)}
</svg>`;
}

// ---------- Small mark (no ribbon / ball, bigger FC) for favicons and avatars ----------
function mark(p = "mark") {
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 240 290" role="img" aria-label="Fight Club">
  <title>Fight Club</title>${shieldBody(p, { fcSize: 128, fcY: 186, starY: 54, showLines: false })}
</svg>`;
}

// ---------- Horizontal lockup: mark + wordmark ----------
function lockup(dark = true, p = "lock") {
  const inner = mark(p).replace(/^<svg[^>]*>/, "").replace(/<\/svg>\s*$/, "").replace(/<title>.*?<\/title>/, "");
  const name = dark ? C.chalk : C.ink, sub = dark ? C.gold : C.pitch;
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 860 290" role="img" aria-label="Fight Club — eFootball Tournaments">
  <title>Fight Club — eFootball Tournaments</title>
  <g>${inner}</g>
  ${textPath(OSWALD, "FIGHT CLUB", 272, 170, 108, 5, name, "", "start")}
  ${textPath(INTER, "EFOOTBALL TOURNAMENTS", 276, 220, 27, 7.4, sub, "", "start")}
</svg>`;
}

writeFileSync(join(outDir, "fight-club-crest.svg"), crest());
writeFileSync(join(outDir, "fight-club-mark.svg"), mark());
writeFileSync(join(outDir, "fight-club-lockup-dark.svg"), lockup(true));
writeFileSync(join(outDir, "fight-club-lockup-light.svg"), lockup(false, "lockl"));
console.log("svgs written to", outDir);
