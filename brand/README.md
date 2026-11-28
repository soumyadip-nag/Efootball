# Fight Club brand assets

| File | Use |
|---|---|
| `fight-club-crest.svg` / `png/crest-*-transparent.png` | Main logo: posters, stream intros and overlays, thumbnails |
| `fight-club-mark.svg` / `png/mark-512-transparent.png` | Simplified badge (no ribbon or ball) for small sizes: website header, favicons, watermarks |
| `fight-club-lockup-dark.svg` / `-light.svg` (and `png/lockup-*`) | Badge plus name side by side: banners, website, documents |
| `png/profile-picture-1080.png` | YouTube, Instagram and WhatsApp profile picture (works with circle cropping) |
| `png/favicon.ico`, `png/favicon-32.png`, `png/apple-touch-icon-180.png` | Browser and phone home-screen icons (copies are in `site/`) |

**Colours:** pitch green `#0f3d25`, stripe `#124a2d`, deep green `#082419`, scoreboard yellow `#ffd60a`, dark gold `#c9a400`, chalk white `#f4f7f2`.
**Fonts:** Oswald Bold for headings and the logo lettering; Inter for body text. Both are free under the SIL Open Font License.

All lettering in the SVGs is converted to outlines, so the logo displays the same everywhere without the fonts installed.

## Editing the logo

`source/build-crest.mjs` generates all the SVGs:

```
npm i opentype.js@1
node build-crest.mjs <folder with oswald-700.ttf, oswald-600.ttf, inter-600.ttf> <output folder>
```

The fonts are available from Google Fonts or Fontsource.
