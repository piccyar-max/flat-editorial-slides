---
name: flat-editorial-slides
description: Generate 16:9 .pptx decks (Sora / Work Sans, Cream / Blu / Oro / Corallo palette) from a JSON outline with a Python generator. Use when the user wants a presentation, deck or slideset built from structured content in this visual system. Not for decks that have their own dedicated brand skills.
---

# flat-editorial-slides

Builds a complete `.pptx` from a JSON outline with `scripts/generate_presentation.py`. The layout code is fixed: the same outline always produces the same deck. Do not rewrite layout code per request.

## Workflow

1. Write the outline: `{"presentation_title": "...", "author": "...", "slides": [...]}` (fields per type below, machine-readable in `schema/slides.schema.json`).
2. Generate: `python3 scripts/generate_presentation.py outline.json output.pptx`
3. Check text rules: `python3 scripts/check_deck.py output.pptx`
4. **Render and look at every slide** before delivering (e.g. LibreOffice headless to PDF, then to PNG). Text fitting is an estimate, not a measurement; the checks in step 3 do not cover layout or overflow.

Errors name the slide: unknown type, missing required field, too many items. Warnings (unknown icon, missing image) go to stderr and the deck is still produced.

## Design system

| Name | Hex | Role |
|---|---|---|
| Cream | `#FFF6E7` | page background |
| White | `#FFFFFF` | card background |
| Blu | `#3D5CFF` | primary accent, the only accent used as text colour |
| Oro | `#FEC400` | decorative fill only, never text |
| Corallo | `#FF8C90` | decorative fill only, never text |
| Ink | `#22242A` | primary text |
| Gray | `#414248` | secondary / body text |
| Gray light | `#ECE7DD` | borders, zebra stripes |

Fonts: Sora (titles, bold) and Work Sans (body). Format: 16:9, 13.333 in x 7.5 in. Contrast ratios for every pairing are printed by `scripts/check_contrast.py`.

### Rules enforced in code

1. One dominant accent per slide, cycling Blu, Oro, Corallo across the deck. The corner mark, the page badge and the slide's decorative shapes share it.
2. Coloured text is always Blu. Oro and Corallo are never text colours.
3. Table header row is always Blu fill with White text.
4. Text on an Oro or Corallo fill is always Ink. White on Oro is 1.60:1 and White on Corallo is 2.23:1, both fail WCAG. If a user asks for white text on yellow or coral, use Ink and say so.
5. Quote slides alternate Blu and Oro on their own counter. Corallo is never a quote background.

Each content slide has a small corner mark (top-left) and a page-number badge (bottom-right). Cover, closing, section and quote slides have no badge; section and quote slides are full-bleed.

## Slide types

All types accept an optional `"notes"` string (speaker notes). Most content types accept `"eyebrow"` and `"subtitle"`. Item limits are enforced. In rows of cards (cards, grid_5, process, roadmap, timeline) all titles share one font size, and so do all descriptions: one long label shrinks the row, it never stands out smaller.

| type | fields | limits |
|---|---|---|
| `cover` | `title`, `subtitle` | long titles split into two lines, never leaving one word alone or ending line one on a short word like "to" or "of"; put `
` in the title to choose the break yourself; very long ones wrap to 3 lines at 28 pt |
| `toc` | `title` (default "Contents"), `sections`: `{number, title, description}` or plain strings | 1 to 6 |
| `section` | `number`, `title`, `subtitle` | full-bleed, accent colour cycles |
| `body` | `title`, `content` (string, or list of 2 strings for two columns) | card height follows the text and is centred vertically |
| `list` | `title`, `items`: strings | 1 to 4 |
| `cards` | `title`, `items`: `{title, description, icon}` | 2 to 4; if one card has an icon, every card reserves the icon row |
| `grid_5` (alias `icons`) | `title`, `items`: `{title, description, icon}` | 1 to 8, 4 per row |
| `quote` | `quote`, `attribution` | no title; Blu / Oro alternate |
| `timeline` | `title`, `events`: `{label, description}` | 1 to 4 |
| `table` | `title`, `headers`, `rows` | 1 to 9 rows |
| `chart` | `title`, `subtitle` | **placeholder box only**, no charting library |
| `roadmap` | `title`, `phases`: `{phase, label, description, icon}` | 1 to 4 |
| `split` | `title`, `content`, `image`, `image_alt`, `image_side` (`left` or `right`) | without `image` a flat accent placeholder is drawn; a missing file warns and falls back to the placeholder |
| `stats` | `title`, `items`: `{value, caption}` | 1 to 4; blocks cycle Blu, Oro, Corallo |
| `process` | `title`, `items`: `{title, description, icon}` | 1 to 5; default icons are used when none is given |
| `closing` | `title` (default "Thank you!"), `contact`: `{email, phone, website}` | |

A complete example with every type is in `examples/demo.json`.

## Icons

Fixed set of 9, drawn with Pillow: `bulb`, `chart`, `briefcase`, `star`, `gear`, `user`, `check`, `search`, `heart`. An unknown name prints a warning and renders an empty chip.

## Dependencies

`python-pptx` and `Pillow` (`pip install -r requirements.txt`). Nothing else.

## Known limitations

- `chart` is a placeholder. Do not tell the user it plots data.
- Slides are built from plain shapes and text boxes, not from PowerPoint slide masters or layout placeholders. Editing works shape by shape, and outline view / screen-reader structure are minimal.
- Sora and Work Sans are referenced by name, not embedded. A machine without them substitutes fallback fonts.
- Text fitting uses a character-count estimate. Always render and check.
- Rendering was verified with LibreOffice only. Open the result in PowerPoint before sending it to a client.
