# PPTX to HTML Converter

Turn a PowerPoint deck into a web page. Text stays text, charts stay charts, links and media keep working, and the result opens in any browser without a server or an internet connection. PowerPoint is never needed: the converter reads the `.pptx` directly.

**[Convert a deck in your browser](https://cskwork.github.io/pptx-to-html-updated/)** · [Architecture](docs/architecture.md) · [Changelog](docs/changelog.md)

The web version runs this same Python code inside the browser tab. The deck is not uploaded.

## Quick start

You need Python 3.7 or newer.

```bash
pip install -r requirements.txt
python scripts/convert_pptx_to_html_v2.py deck.pptx output/
```

Open `output/deck.html`.

| Option | What it does |
|---|---|
| `--single-file` | Also writes `deck.single.html` with pictures and media inside it, ready to email |
| `--skip-hidden` | Leaves out slides that are hidden in PowerPoint |

A third positional argument (`dpi`) is still accepted so older scripts keep working. It has no effect: pictures are always copied at their original resolution.

From Python:

```python
from scripts.convert_pptx_to_html_v2 import EnhancedPPTXToHTMLV2

html_path = EnhancedPPTXToHTMLV2("deck.pptx", output_dir="output", skip_hidden=True).convert()
# None if the deck could not be converted
```

`convert.sh` (macOS, Linux) and `convert.bat` (Windows) wrap the same command and offer to open the result. `convert.sh` also passes on `--single-file` and `--skip-hidden`; on Windows, use the Python command for these two.

## What you get

```
output/
├── deck.html            # the presentation
├── deck.css / deck.js   # styles and viewer
├── chart.umd.js         # Chart.js 4.4.1 (MIT), only when the deck has charts
├── deck.single.html     # only with --single-file
├── deck_report.md       # counts, warnings and errors
├── conversion.log
└── assets/              # pictures, video and audio
```

### Viewer

| Action | Keys and gestures |
|---|---|
| Next, previous | Arrow keys, Space, Page Up/Down, swipe, on-screen buttons |
| First, last | Home, End |
| All slides | `O` |
| Full screen | `F`. On a phone held upright, wide slides are turned sideways to fill the screen |
| All axis titles, names and numbers of a chart | `D` or the chart button in the bar. You can also tap the chart, or point at it and choose **View data**. On small screens the chart is drawn again at a readable size |
| Language | English or Korean, from the browser. Add `?lang=ko` or `?lang=en` to choose |
| Link to one slide | Add `?slide=3` to the address |
| Save as PDF | Print from the browser. Each slide becomes one page. |

### Put it online

Upload the whole output folder to any static web host. The folder in the web version's ZIP has an `index.html` that opens the deck, so its address works without a file name. The command line does not write that file; link to `deck.html` instead.

A page that shows a deck in an `<iframe>` can post `{ pptxSlide: 3 }` or `{ pptxStep: 1 }` to it to change the slide. The deck posts `{ pptxExpand: true }` when it wants the whole window and `{ pptxExpand: false }` afterwards. Both work without this.

## What converts, and its limits

| In the deck | In the web page | Limits |
|---|---|---|
| Text | Fonts, sizes, colours, bullets, numbering and spacing, including everything set on the layout or master | Fonts embedded in the deck are not carried over and are listed in the report. On a computer without the original font, a similar one is used and lines can break differently |
| Charts | Bar, column, line, area, pie, doughnut, scatter, radar, bubble and combined charts, drawn by Chart.js | 3D charts are drawn flat. Labels, axes and tooltips keep the currency signs, units and decimals of the deck; fractions, dates and scientific formats are shown as plain numbers and reported. Axes that PowerPoint shows in thousands or millions are written out in full. Each chart uses one text size. A chart can have a second value axis, at the right or, for horizontal bars, at the top; its bars stand beside the others instead of over them. When the deck hides that second axis, its series share the first scale. Axis combinations that cannot be read reliably become a table, and the report says so. Logarithmic axes are drawn with even steps, also with a line in the report. A second category axis is not drawn, and its names are listed in **View data**. Where space is short, long names and axis titles end in “…”, and some category names and value labels are left out. A chart that is too small for its text becomes a table. Point at a chart, tap it or press Tab, then choose **View data** to see every axis title, name and number in full. Of categories with several levels, such as quarters under years, the chart shows the innermost level and the table shows all. Stock, surface and pie-of-pie charts become a table of their numbers. Map, waterfall, treemap and other newer charts are skipped with a warning |
| Tables | Merged cells, header and total rows, banding, borders | Built-in styles that PowerPoint does not store in the file lose their colours, except the default Medium Style 2 family |
| Shapes | Common presets, connectors and freeform outlines as SVG | Other presets become rectangles. Pattern fills, fills shared by a group and outlines defined by formulas are not reproduced. All are reported |
| Animations | Entrance effects, played in order when the slide opens | They do not wait for clicks. Exit, emphasis and motion path effects are skipped |
| Links | Web links and jumps between slides | Links that run a program or open a local file are removed |
| Pictures, media | Original files, with cropping; video and audio controls | WMF, EMF and TIFF pictures cannot be shown by browsers and are reported |
| SmartArt | The drawing PowerPoint saved with the diagram | Without that drawing, the text is shown as a list |

Speaker notes, comments, slide transitions and macros are left out. Reflections appear in Chromium and Safari, not in Firefox.

One broken element does not stop a conversion. It is skipped, logged and listed in the report.

## Troubleshooting

- **File name with spaces or Korean characters:** put it in quotes, for example `./convert.sh "(한글) 파일명.pptx"`.
- **"Old .ppt file or a password-protected deck":** open it in PowerPoint, remove the password, and save it as `.pptx`.
- **Fonts look different:** the page uses the fonts installed on the computer that opens it. Install the font there, or choose one most computers have, such as Arial. Embedding fonts in PowerPoint does not help: PowerPoint stores them in a compressed format that this converter does not read.
- **Something is missing:** read `deck_report.md`. It names the slide and the reason.

## Development

```bash
pip install -r requirements-dev.txt
python -m pytest tests
python tools/build_site.py      # after changing scripts/: refreshes the web converter and the sample page
```

```
├── scripts/                         # the converter; see docs/architecture.md
│   ├── convert_pptx_to_html_v2.py   # command line and slide processing
│   ├── browser_entry.py             # entry point for the web version
│   ├── number_format.py, messages.py  # Excel number formats; messages in English and Korean
│   ├── bundle.py, viewer/           # page assembly and the slide viewer
│   ├── placeholders.py, text_styles.py, theme.py   # what a slide inherits
│   └── chart_extractor.py, shape_geometry.py, animation_handler.py, ...
├── tools/                           # builds the sample deck and the site files
├── tests/
├── docs/                            # website and documentation
└── SKILL.md                         # agent skill manifest
```

`docs/demo/sample-deck.pptx` is generated by `tools/build_demo_deck.py`. The company and every number in it are invented.

## Using it as an agent skill

The repository ships a `SKILL.md`. Point Claude Code or a similar agent at it and ask for a deck to be converted.
