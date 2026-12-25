---
name: pptx-to-html
description: Convert a PowerPoint .pptx into a browser presentation using the bundled converter, preserving supported formatting and media while reporting conversion gaps. Use when the requested output is HTML, not when editing the source deck.
---

# PowerPoint to HTML Converter

Convert the supplied presentation and verify it against the original. Keep the PPTX authoritative; do not promise complete or percentage-based visual fidelity without measured comparison.

## Convert

Use the user's input and output paths. Resolve the script relative to this skill directory, not a hardcoded host installation:

```bash
python3 <skill-dir>/scripts/convert_pptx_to_html_v2.py /abs/input.pptx /abs/output-dir
```

Add `--single-file` when the user wants one file to send, and `--skip-hidden` to leave out slides hidden in PowerPoint. Pictures always keep their original resolution; a third positional DPI argument is accepted for older callers and has no effect. Fonts that PowerPoint embeds in the deck (`.fntdata`) are not converted; the report names them. `fonttools` from [requirements.txt](requirements.txt) is needed only for decks that carry a `ppt/fontTable.xml`, which PowerPoint does not write.

The converter writes `<input-stem>.html`, a report, conversion log, and an `assets/` directory. Inspect the reported paths instead of assuming a fixed filename. Keep the whole folder together when delivering it: styles, scripts, `chart.umd.js`, and `assets/` are separate files. `<input-stem>.single.html` is the exception and stands alone. Neither needs an internet connection.

## Supported paths and limits

Inspect the result for features actually present in this deck:

| Feature | Converter path | What to verify |
|---|---|---|
| Text, shapes, backgrounds, images, tables, hyperlinks, media | Main converter | Position, layering, formatting, missing content, links, and browser media playback |
| Charts | `scripts/chart_extractor.py` | Extracted series/labels and chart type; number formats kept; 3D is drawn flat, stock and surface charts become a table of their numbers |
| Custom shapes | `scripts/shape_geometry.py` | SVG geometry and positioning |
| SmartArt | `scripts/smartart_parser.py` | Drawn from the saved diagram drawing; without one, only a text list appears |
| Animations and effects | `scripts/animation_handler.py` | Entrance effects autoplay in order instead of waiting for clicks; exit, emphasis and path effects are skipped |
| Fonts | `scripts/font_manager.py` | Availability, fallback, embedding permissions, and resulting line wraps |

Advanced geometry, custom fonts, animations, and unsupported actions can degrade. The converter may continue after an element fails; exit 0 alone is not proof that every element survived. Read `conversion.log` and the generated report for warnings. Do not run embedded macros or publish the deck merely to convert it.

## Verify and deliver

- Compare slide count, order, visible text, media, tables/charts, and any warned-about elements with the source.
- Inspect representative slides and every known conversion gap in a browser, including dense/overlapping content and the requested viewport sizes.
- Exercise navigation and the hyperlinks/media relevant to the deck. Report unavailable codecs, font substitutions, broken assets, or network requirements.
- If only static checks ran, say so; do not claim browser fidelity or successful playback.

Return the actual HTML path and any required assets, plus material limitations. Use the host's normal file links; do not assume `computer://` URLs are supported.

For a converter implementation change, read [docs/architecture.md](docs/architecture.md) and repository instructions first. Keep layout/image DPI separate, XML namespace handling, relationship caching, relative asset links, and element-level error reporting intact. Validate changed behavior with a deck that exercises it.
