---
name: unpad-presentation
description: Build presentations (PowerPoint .pptx) in the official Universitas Padjadjaran (Unpad) brand, using the official Unpad PowerPoint template, logos, colours and fonts. Use this skill whenever someone wants slides, a deck, a presentation, "PPT", "bahan presentasi", "slide paparan", "materi presentasi" or a pitch for Unpad, a faculty, unit, directorate, programme, student organisation or event at Universitas Padjadjaran, even if they do not mention the brand or the template. Also use it when they ask what Unpad's brand colours, fonts or logo rules are, or want other material (poster, report, web page) to look "on-brand Unpad".
---

# Unpad presentation

This skill turns content into a deck built on the **official Unpad PowerPoint
template** (16:9), so the result already has the right logo, supergraphic,
colours, fonts and footer. The person only has to bring the content.

What is bundled:
- `assets/unpad-template.pptx`: the official template (12 sample layouts).
- `assets/logos/`: wordmark, reverse wordmark, emblem, "P" monograms (PNG).
- `scripts/build_deck.py`: builds a .pptx from a JSON outline. Standard-library
  Python only; no installs needed.
- `scripts/render_preview.py`: renders the .pptx to PNG for a visual check
  (LibreOffice, or Keynote on macOS).
- `references/slide-types.md`: every slide type, its fields and text limits.
  **Read it before writing an outline.**
- `references/brand-guidelines.md`: colours, fonts, logo rules, naming. Read it
  when making anything other than a template deck, or when adding custom
  elements (charts, diagrams) to a deck.

## Workflow

### 1. Understand the talk

Find out, from the request or by asking briefly:
- the topic and the **one thing** the audience should remember,
- who the audience is (rektorat, dosen, mahasiswa, mitra, public) and how long
  the talk is (a rough guide: one slide per 1-2 minutes),
- the language. Write the slides in the language the person writes to you in.
  Indonesian is the default for Unpad audiences.
- which materials exist: notes, a document, data, photos. Read anything they
  give you before planning.

If they have no content yet, help them build it: propose a storyline first.
Don't fill slides with placeholder text.

### 2. Plan the outline and confirm it

Draft the deck as a short list in chat: slide number, slide type, and the key
message of each slide. Ask the person to confirm or adjust before building. This
catches wrong assumptions cheaply. Skip this only for very small decks (≤ 4
slides) or when they've asked you to just go ahead.

Good Unpad decks follow a simple rhythm:
- open with `cover` or `cover-photo`,
- use a `section` / `section-monogram` divider for each part of a longer deck
  (more than ~8 slides). Alternate the two divider styles for variety,
- one message per content slide: the **title** names the topic, the yellow
  **highlight** states the takeaway, the **body** gives 2-5 supporting points,
- vary the layouts (`content-photo`, `content-hero`, `content-visual`,
  `timeline`, `cards`, `pillars`) so that consecutive slides don't all look the
  same,
- close with `closing` (and optionally `logo`).

Put details, numbers and talking points in `notes` (speaker notes) rather than
cramming them onto the slide. Slides are read in seconds; the notes help the
presenter.

### 3. Write the outline JSON and build

Write `outline.json` next to where the deck should go (see
`references/slide-types.md` for every field), then run:

```bash
python3 <skill-dir>/scripts/build_deck.py outline.json "Nama Presentasi.pptx"
```

The script prints warnings when text exceeds the comfortable length for a field,
or when a card has no photo. Fix every length warning by shortening the text,
moving detail to the notes, or splitting the slide. Then rebuild. Overlong text
pushes boxes into the elements below them, which looks broken.

Charts and diagrams: the template has no native chart. Draw the chart as a PNG in
the brand colours (yellow `#F3B329`/`#FDB913`, orange `#EB8B2D`, greys
`#636462`/`#8A8B8A`/`#B4B5B4`, black text, white background, Noto Sans or a plain
sans-serif) and place it on a `content-visual` slide. Keep it to the one point
the slide makes. Use whatever is available, in this order:
- matplotlib (`python3 -c "import matplotlib"` to check),
- an SVG you write by hand, converted to PNG with `rsvg-convert`, headless
  Chrome/Chromium (`--headless --screenshot --window-size=1600,1600`), or on macOS
  `qlmanage -t -s 1600 -o outdir chart.svg`,
- if nothing can make a PNG, use `content-photo` or `content-hero` and state the
  numbers in the highlight and body instead.

Make the image square (around 1600×1600 px), because the visual area is square.

Timeline columns are narrow. Keep each word in a timeline heading to about 10
characters, because Indonesian words like "Pengembangan" break mid-word. The
script warns about this.

Photos: use the person's own photos when they have them (`content-photo`,
`cards`). Never invent or download images of real people or places and present
them as Unpad's own.

### 4. Check it visually

```bash
python3 <skill-dir>/scripts/render_preview.py "Nama Presentasi.pptx" preview/
```

Look at every slide image. Check for text that overflows or overlaps,
leftover template text ("Lorem ipsum", "Title for Slide", "Gambar Hanya Sebagai
ilustrasi"), and photos cropped badly. Fix and rebuild. If no renderer is
available, say so and tell the person to check the file in PowerPoint. Don't
claim you verified something you couldn't see.

The script tries LibreOffice first and falls back to Keynote on macOS (Keynote
opens briefly). The renderer may substitute fonts when Noto Sans isn't
installed, so small width differences against PowerPoint are expected.

### 5. Hand over

Give the person the .pptx path and a one-line summary of the deck. Mention:
- the file opens and edits normally in PowerPoint, Keynote or Google Slides,
- for the exact look, install **Noto Sans** (free, Google Fonts) and
  **Unpad Sans** (from the Unpad marketing site) on the presenting computer,
- which slides still use template placeholder photos (from the script warnings),
  so they can swap in their own.

## Brand rules worth remembering

Full details are in `references/brand-guidelines.md`. The ones that come up most:
- Write **Universitas Padjadjaran** (never translated, keep "dj") and **Unpad**
  (not "UNPAD", never "UP").
- The wordmark is the everyday logo. The **emblem** is for ceremonial or official
  documents only. Don't add it to an ordinary deck unless asked.
- Never stretch, recolour or re-arrange the logo. Use the reverse (white +
  yellow) version on dark backgrounds or photos.
- Yellow and black lead. Red is for small accents only.

## When the template doesn't fit

If the person needs something the slide types can't do (a table, a four-column
layout, a custom diagram), build the deck with the script first, then tell them
which slide to adjust by hand in PowerPoint. Alternatively, render the
complex content as an image for a `content-visual` slide. Don't hand-edit the
template XML for one-off layouts. That is fragile, and the result is hard for
them to maintain.

For non-slide material (a poster, an HTML page, a report cover), don't use the
script. Apply `references/brand-guidelines.md` directly and use the logo files
from `assets/logos/`.
