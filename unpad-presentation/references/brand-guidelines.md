# Unpad brand guidelines (summary)

Source: the official identity pages of Universitas Padjadjaran's marketing office
(pemasaran.unpad.ac.id: /identitasunpad, /warnaunpad, /hurufunpad, /supergraphic,
/internalcolateral, /eksternalcolateral). Check those pages if something here looks
out of date.

## Naming

- Full name: **Universitas Padjadjaran**. Capitalise each word. Keep the old "dj"
  spelling. Do not translate it (not "Padjadjaran University").
- Short brand name: **Unpad**. Only the first letter is capitalised (not "UNPAD").
  Never abbreviate to initials such as "UP".
- Tagline on the official logo lock-up: "Rooted in Culture, Driven by Impact".

## Colours

| Name (meaning) | HEX | RGB | CMYK | Pantone |
|---|---|---|---|---|
| Kuning ("Pijar Intelektual") | `#FDB913` | 253 185 19 | 0 30 100 0 | 7549 C |
| Hitam ("Tekad yang Tangguh") | `#000000` | 0 0 0 | 0 0 0 100 | Black C |
| Merah ("Semangat Katalis") | `#ED1C24` | 237 28 36 | 0 100 100 0 | 185 C |
| Putih ("Teguh dalam Prinsip") | `#FFFFFF` | 255 255 255 | 0 0 0 0 | White C |

Tints of 80%, 60% and 40% of each main colour are allowed.

Colours actually used inside the PowerPoint template (match these when adding
shapes to a deck built from it):

| Use | HEX |
|---|---|
| Accent yellow (website line, highlight text, timeline card) | `#F3B329` |
| Accent orange (last timeline card) | `#EB8B2D` |
| Title text | `#000000` |
| Subtitle text | `#777776` |
| Grey ramp (timeline cards) | `#B4B5B4`, `#8A8B8A`, `#636462` |

Red is a primary brand colour but the template barely uses it. Keep it for small
accents (a key number, a warning), not for large areas.

Faculties have their own colours (CMYK only on the website). For a faculty deck,
the supergraphic may take the faculty colour for **internal** material. External
material keeps the main Unpad colours.

## Typography

- **Unpad Sans** (Regular, Bold): primary typeface for headlines. Download from
  the "huruf" page (it is not on Google Fonts).
- **Noto Sans** (Regular, Medium, Bold): secondary typeface. It may replace Unpad
  Sans everywhere, and it is the body typeface. Free from Google Fonts.
- The template uses Noto Sans Bold for titles, Noto Sans Medium for subtitles and
  body, and Unpad Sans Bold only for the "Gambar Hanya Sebagai ilustrasi"
  watermarks (which the build script removes).
- The .pptx embeds Noto Sans Bold and Unpad Sans Bold. Noto Sans Medium is not
  embedded, so a computer without Noto Sans shows a fallback font for body text.

## Logo

Variants:
- **Wordmark "Unpad"** (with or without the tagline): the default for all
  communication, formal to casual. Faculties must use the wordmark lock-up in
  external communication.
- **Emblem** (the yellow shield): sacred and ceremonial use only (official
  documents, graduation, institutional legitimacy). Do not use it as decoration.
- **Monograms "P" and "UP"**: graphic accents (the template uses the big "P" on a
  section divider).

Rules:
- Minimum size: 2 cm for the logo, 3 cm with the tagline (print and screen).
- Clear space around the logo equals the height of the "a" in the wordmark. Keep
  text, images and graphics out of it.
- On white: full-colour logo (black letters, yellow flame).
- On a brand-colour or dark background: Yellow Reverse (white letters, yellow
  flame), White Reverse or Black Reverse.
- On a photo: pick the version that stays readable.
- Never stretch, recolour, rotate, re-arrange or add effects to the logo.
- Placement on key visuals and slides: top-left (cover, divider) or top-right
  (content slides), as the template already does.
- Co-branding with the emblem: the wordmark sits opposite the emblem and is 60-80%
  of the emblem's height. With partner logos: align them on one line, equal
  visual weight.

Logo files in this skill (`assets/logos/`):
| File | Use |
|---|---|
| `unpad-wordmark.png` | full-colour wordmark for light backgrounds |
| `unpad-wordmark-reverse.png` | white + yellow wordmark for dark backgrounds/photos |
| `unpad-emblem.png` | emblem (ceremonial/official only) |
| `unpad-monogram-p.png` | "P" monogram, light backgrounds |
| `unpad-monogram-p-reverse.png` | "P" monogram, dark backgrounds |

## Supergraphic "Flame of Growth"

The layered flame shape (grey-white bands ending in yellow) is taken from the
flame in the logo and stands for continuous growth. It may be rotated, flipped,
scaled or cropped, as long as it never competes with the content. The template
already places it on the cover, dividers, and the bottom-right corner of
content slides.

## Presentation template

- Official "Template Power Point Unpad", 16:9 widescreen, bundled as
  `assets/unpad-template.pptx`.
- Every slide shows `www.unpad.ac.id` bottom-left in yellow, and content slides
  carry a two-digit page number bottom-right.
- Text is left-aligned. Titles are short (one line), subtitles grey.
- Photos marked "Gambar Hanya Sebagai ilustrasi" in the template are
  placeholders ("image for illustration only"). Replace them with real images or
  use a layout whose photo is part of the design.
