# flat-editorial-slides

Generate a 16:9 `.pptx` deck from a JSON outline. The layout code is fixed, so the same outline always produces the same deck, and the design rules (palette, fonts, accent cycle, text contrast) are enforced by the script instead of being left to the person or the model writing the content.

![All 23 slides of the demo deck](examples/preview.png)

The demo deck above is generated from [`examples/demo.json`](examples/demo.json); the resulting file is [`examples/demo.pptx`](examples/demo.pptx).

## Quick start

```bash
pip install -r requirements.txt
python3 scripts/generate_presentation.py examples/demo.json my_deck.pptx
python3 scripts/check_deck.py my_deck.pptx
```

Requires Python 3 with `python-pptx` and `Pillow`. Install the fonts [Sora](https://fonts.google.com/specimen/Sora) and [Work Sans](https://fonts.google.com/specimen/Work+Sans) on the machine that opens the deck; they are referenced by name, not embedded.

## Outline format

```json
{
  "presentation_title": "Quarterly review",
  "author": "Your name",
  "slides": [
    {"type": "cover", "title": "Quarterly review", "subtitle": "Q3"},
    {"type": "list", "title": "Priorities", "items": ["One", "Two", "Three"]},
    {"type": "closing", "title": "Thank you", "contact": {"email": "me@example.com"}}
  ]
}
```

There are 16 slide types: `cover`, `toc`, `section`, `body`, `list`, `cards`, `grid_5`, `quote`, `timeline`, `table`, `chart`, `roadmap`, `split`, `stats`, `process`, `closing`. Fields and item limits for each are in [`SKILL.md`](SKILL.md) and in the machine-readable [`schema/slides.schema.json`](schema/slides.schema.json). Any slide can carry a `"notes"` string for speaker notes.

Mistakes fail loudly and name the slide, for example `error: slide 3: 'list' slide allows at most 4 items, got 5`. Unknown icon names and missing image files print a warning and the deck is still produced.

## Design system

| Name | Hex | Role |
|---|---|---|
| Cream | `#FFF6E7` | page background |
| White | `#FFFFFF` | card background |
| Blu | `#3D5CFF` | primary accent, the only accent used as text colour |
| Oro | `#FEC400` | decorative fill only, never text |
| Corallo | `#FF8C90` | decorative fill only, never text |
| Ink | `#22242A` | primary text |
| Gray | `#414248` | secondary text |
| Gray light | `#ECE7DD` | borders, zebra stripes |

Titles are set in Sora Bold, body text in Work Sans. The palette was defined for this project.

### Rules the script enforces

1. One dominant accent per slide, cycling Blu, Oro, Corallo across the deck. The corner mark, page badge and decorative shapes share it.
2. Coloured text is always Blu.
3. Table header rows are always Blu fill with white text.
4. Text on an Oro or Corallo fill is always Ink. White on Oro is 1.60:1 and white on Corallo is 2.23:1, so both fail WCAG and are never used.
5. Quote slides alternate Blu and Oro on their own counter; Corallo is never a quote background.

`scripts/check_contrast.py` prints the WCAG contrast ratio of every text/background pairing in use. Every pairing the generator uses passes AA for normal text (the lowest is Blu on Cream at 4.69:1).

## Checks

- `scripts/check_contrast.py` computes the contrast table from the palette.
- `scripts/check_deck.py deck.pptx` opens a generated file and verifies that every text run uses Sora or Work Sans and a permitted text colour (Ink, Gray, White or Blu; Oro and Corallo are rejected). It does not check layout, overflow, or that white text sits on Blu. Open the deck and look at it.

## Limitations

- The `chart` slide is a labelled placeholder box. There is no charting library; it does not plot data.
- Slides are built from plain shapes and text boxes, not PowerPoint slide masters or layout placeholders. Editing works shape by shape, and outline view and screen-reader structure are minimal.
- Text fitting uses a character-count estimate, not real font metrics. Very long text can still look cramped or overflow: render the deck and check every slide. A very long cover title wraps to three lines at 28 pt. The cover splits a title so no word is left alone on a line; to choose the break yourself, put `
` in the title.
- Output was verified by rendering with LibreOffice. It has not been tested in PowerPoint, Keynote or Google Slides.
- Icons are a fixed set of nine (`bulb`, `chart`, `briefcase`, `star`, `gear`, `user`, `check`, `search`, `heart`) drawn with Pillow.
- Labels the generator writes itself ("Contents", "Thank you!", "[Image: ...]", "[Chart placeholder: ...]") are in English; the first two can be replaced with the slide's `title` field, in any language.

## Use as a Claude skill

The repository root is laid out as a skill: [`SKILL.md`](SKILL.md) describes the workflow and the rules for the model, and the generator lives in `scripts/`. Copy the folder into your skills directory to use it from Claude. The script also works on its own without Claude.

## Project layout

```
SKILL.md                         instructions for Claude (workflow, rules, slide types)
scripts/generate_presentation.py the generator
scripts/check_deck.py            text rule checker for a generated deck
scripts/check_contrast.py        WCAG contrast table
schema/slides.schema.json        JSON schema for the outline
examples/demo.json               an outline using all 16 types
examples/demo.pptx               the generated result
examples/preview.png             contact sheet of the demo
requirements.txt
LICENSE
```

## Acknowledgements

Built with [python-pptx](https://github.com/scanny/python-pptx) and [Pillow](https://github.com/python-pillow/Pillow). Typefaces: [Sora](https://fonts.google.com/specimen/Sora) and [Work Sans](https://fonts.google.com/specimen/Work+Sans), both under the SIL Open Font License.

## License

MIT. See [`LICENSE`](LICENSE).
