# Slide types for `scripts/build_deck.py`

The outline is a JSON file:

```json
{
  "slides": [
    {"type": "cover", "title": "...", "subtitle": "...", "notes": "speaker notes"},
    ...
  ]
}
```

Common fields on every slide:
- `notes`: speaker notes (string; "\n" for new lines). Optional but recommended.
- `page_number`: set to `false` to hide the page number on slides that have one.

Text fields accept a string or a list of strings. Each list item or "\n" makes a
new paragraph. In `body`, start a line with `- ` to make it a bullet, and use an
empty string `""` for a blank spacer line. Optional fields that are left out are
removed from the slide (no empty boxes are left behind).

Image paths are relative to the outline file (or absolute). Only PNG and JPEG
work; convert other formats first (on macOS: `sips -s format png in.webp --out
out.png`).

The character limits below are what fits comfortably at the template's font
size. The script warns when a field is longer. Shorten the text or split the
slide rather than ignoring the warning, because text boxes grow downward and
start to overlap other elements.

---

## Opening

### `cover`
White slide with the flame supergraphic and the logo + tagline top-left.
| Field | Required | Limit |
|---|---|---|
| title | yes | ~22 chars (one line) |
| subtitle | no | ~40 chars |

### `cover-photo`
Same, with the Unpad flame monument photo on the right. The title may span two
lines (use "\n"): ~20 chars per line.
| Field | Required | Limit |
|---|---|---|
| title | yes | ~40 chars, 2 lines |
| subtitle | no | ~40 chars |

## Section dividers

### `section`
Title top-left, large supergraphic bottom-right, logo top-right.
| title | yes | ~24 chars |
|---|---|---|
| subtitle | no | ~40 chars |

### `section-monogram`
Big "P" monogram on the left, title right-of-centre. Use it to vary the rhythm
when a deck has several sections.
| title | yes | ~22 chars |
|---|---|---|
| subtitle | no | ~36 chars |

## Content

All content slides share: `title` (required, ~28 chars), `subtitle` (optional,
~45 chars, grey line under the title).

### `content-photo`
Left: yellow `highlight` sentence + `body` text. Right half: a photo.
| Field | Required | Limit |
|---|---|---|
| highlight | no | ~55 chars (2 lines) |
| body | no | ~380 chars / ~8 short lines |
| image | no | PNG/JPEG, cropped to fill the right half (portrait or square works best). Without it, the template's campus photo stays. |

### `content-hero`
Same text layout over a fixed photo of a student + supergraphic (no `image`
field). Good for people-centred messages: students, services, impact.

### `content-visual`
Left: highlight + body. Right: a square area for a chart, diagram, screenshot or
infographic. `image` is **required** (the template graphic is a lorem-ipsum
placeholder). The image is fitted whole (letterboxed), never cropped.

## Structured layouts

### `timeline`
2-5 coloured cards on an arrow line, for phases, milestones, years or process
steps. The colours run grey → yellow → orange, so the last step is always the
most prominent.
```json
{"type": "timeline", "title": "Peta Jalan", "subtitle": "2026-2028",
 "steps": [
   {"label": "Q1 2026", "heading": "Audit Sistem", "text": "Inventaris aplikasi"},
   {"label": "Q3 2026", "heading": "Integrasi", "text": "Satu data Unpad"}
 ]}
```
Per step: `label` ~12 chars (fits the pill), `heading` ~20 chars (2 short
lines), `text` ~55 chars (optional).

### `pillars`
Three short statements in white over a fixed three-photo campus collage. Use for
values, pillars, goals. Exactly 3 `items` (strings, ~40 chars each).
```json
{"type": "pillars", "title": "Tiga Pilar", "items": ["Infrastruktur andal", "Data terintegrasi", "SDM kompeten"]}
```

### `cards`
Three cards, each with a rounded photo, heading and one or two lines of text.
Use for teams, programmes, services, features. Exactly 3 `items`.
```json
{"type": "cards", "title": "Layanan Kami",
 "items": [
   {"heading": "Infrastruktur", "text": "Jaringan dan server", "image": "foto1.jpg"},
   {"heading": "Aplikasi", "text": "Pengembangan sistem", "image": "foto2.jpg"},
   {"heading": "Keamanan", "text": "Keamanan siber", "image": "foto3.jpg"}
 ]}
```
`heading` ~20 chars, `text` ~80 chars. Photos are cropped to a square; without
one the template's placeholder campus photo is shown (the script warns).

## Closing

### `closing`
"Thank you / Terima Kasih" with the university address block. Every field is
optional; leaving them out keeps the template's bilingual text and official
address.
| Field | Default |
|---|---|
| title | "Thank you" |
| subtitle | "Terima Kasih" |
| contact | Universitas Padjadjaran, both campus addresses, www.unpad.ac.id |

`contact` takes a list of lines. Lines that start with `www.` or `http` are
styled in the accent yellow (for example a unit's website or email address
written as a URL).

### `logo`
Only the logo + tagline on the supergraphic. No fields. A clean final slide, or a
holding slide before the talk starts.
