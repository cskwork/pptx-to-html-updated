# AGENTS.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

PowerPoint to HTML Converter (Phase 2) - A production-ready Python tool that converts .pptx presentations to HTML that opens offline. The same code runs in the browser on the project site (Pyodide). Do not state fidelity percentages; none has been measured. Supports charts, custom shapes, SmartArt, animations, tables, videos, and more.

## Essential Commands

### Installation & Setup
```bash
# Install dependencies (required first time)
pip install -r requirements.txt

# Dependency: fonttools (only for decks with ppt/fontTable.xml; PowerPoint .fntdata fonts are reported, not converted)
```

### Running Conversions

```bash
# Phase 2 converter (recommended - full features)
python scripts/convert_pptx_to_html_v2.py <input.pptx> [output_dir] [--single-file] [--skip-hidden]

# Examples:
python scripts/convert_pptx_to_html_v2.py presentation.pptx output/
python scripts/convert_pptx_to_html_v2.py presentation.pptx output/ --single-file  # one file to send
```

### Tests

```bash
pip install -r requirements-dev.txt
python -m pytest tests
python tools/build_site.py   # after any change in scripts/; tests/test_site.py fails until this runs
```

Place tests in `tests/test_<module_name>.py`.

## Architecture Overview

### Modular Design (Phase 2)

The converter follows a **separation of concerns** architecture with specialized modules:

```
EnhancedPPTXToHTMLV2 (Main Orchestrator)
    ├── ConversionLogger         → Logging & statistics tracking
    ├── Theme                    → Theme colours, fonts, background fills, colour maps
    ├── PlaceholderContext       → What a slide shape inherits from layout and master
    ├── text_styles              → Merges inherited text formatting layers
    ├── ChartExtractor           → PowerPoint charts → Chart.js
    ├── ShapeGeometryConverter   → Custom shapes → SVG paths
    ├── smartart_parser          → SmartArt text when no drawing is stored
    ├── AnimationHandler         → Entrance animations and shadows → CSS
    ├── FontManager              → Names PowerPoint embedded fonts; converts fontTable.xml fonts
    ├── links, package_paths     → Link safety rules, ZIP path rules
    └── bundle + viewer/         → Page assembly, single-file output, viewer CSS/JS
```

**Key principle:** Each module handles ONE responsibility. The main converter (`convert_pptx_to_html_v2.py`) orchestrates, but delegates all specialized tasks to dedicated modules.

### Critical Architectural Patterns

1. **Fixed layout DPI**
   - `layout_dpi = 96`: Fixed for browser rendering. Use `emu_to_layout_px()` for every size and position
   - The `dpi` argument is kept for older callers and has no effect. Pictures are copied, not resampled

2. **Graceful Degradation**
   ```python
   try:
       # Attempt Phase 2 feature (chart, custom shape, etc.)
       chart = extract_chart(...)
   except Exception as e:
       logger.warning("Feature extraction failed", exception=e)
       # Continue conversion, skip failed element
   ```
   **Critical:** Never let a single element failure stop the entire conversion

3. **Relationship File Caching**
   ```python
   self.rels_cache = {}  # Prevents repeated XML parsing
   ```
   PPTX files have complex relationship webs - cache aggressively

4. **Z-index Management**
   - Elements layer using incrementing z-index
   - Counter in `self.z_index_counter`
   - Call `_next_z_index()` for each element

### Data Flow (Conversion Process)

```
1. PPTX Unpacking (ZipFile) → XML parsing
2. For each slide:
   - Extract background (solid/gradient)
   - Extract animations
   - Process shapes:
     - Regular shapes (p:sp) → position, fill, text, hyperlinks
     - Graphic frames (p:graphicFrame):
       - Charts → ChartExtractor → Chart.js canvas
       - Tables → HTML table elements
       - SmartArt → SmartArtParser → text hierarchy
     - Custom geometries → ShapeGeometryConverter → SVG
3. Generate HTML:
   - Slide containers with backgrounds
   - Positioned elements (absolute positioning)
   - Chart.js initialization scripts
   - CSS animations
   - Navigation controls
4. Output: see "Output Structure"
```

## File Organization

```
scripts/
├── convert_pptx_to_html_v2.py    # Main converter and CLI - START HERE
├── browser_entry.py               # Entry point for the web version (docs/convert-worker.js)
├── bundle.py                      # HTML/CSS/JS assembly, --single-file
├── viewer/                        # Viewer CSS and JS, vendored Chart.js
├── theme.py, placeholders.py, text_styles.py   # Inheritance rules
├── package_paths.py, links.py     # Path and link rules
├── number_format.py               # Excel number formats → sections used by the table and the viewer
├── messages.py                    # Every message for the user, with its Korean version
├── logger.py                      # Logging system with statistics
├── chart_extractor.py             # Chart → Chart.js conversion
├── shape_geometry.py              # DrawingML → SVG path conversion
├── smartart_parser.py             # SmartArt text fallback
├── animation_handler.py           # Animations + shadow/reflection
└── font_manager.py                # Embedded fonts: report .fntdata, convert fontTable.xml fonts

tools/
├── build_demo_deck.py             # Writes docs/demo/sample-deck.pptx (invented data)
└── build_site.py                  # Writes docs/converter.zip and the converted sample

docs/
├── index.html, styles.css, app.js   # Project site
├── language.js, strings.js        # Page language; Korean text and run-time messages
├── converter.js, convert-worker.js, preview.html   # Web converter
├── architecture.md                # Detailed technical architecture (Korean)
├── changelog.md                   # Version history
└── high_fidelity_plan.md          # Feature planning

SKILL.md                           # Complete feature reference for Claude Code skill
README.md                          # User-facing documentation
QUICKSTART.md                      # 5-minute setup guide
```

## XML Namespaces (Critical Reference)

```python
ns = {
    'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
    'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart',
}
```

**Always use namespace prefixes in XPath queries:**
```python
shape.find('.//a:rPr', ns)  # ✅ Correct
shape.find('.//rPr')        # ❌ Will fail silently
```

## Core Conversion Concepts

### 1. EMU to Pixel Conversion

```python
# EMU (English Metric Units) = PowerPoint's coordinate system
# Formula: px = (emu / 914400) * dpi

# Layout positioning (always 96 DPI)
self.emu_to_layout_px(emu)  # Use this for position, width, height

```

### 2. Element Extraction Pattern

Every element follows this pattern in `convert_pptx_to_html_v2.py`:
1. Extract position (`extract_shape_position`)
2. Extract fill color/gradient (`extract_shape_fill`)
3. Extract border (`extract_shape_border`)
4. Extract text with formatting (`extract_text_with_formatting`)
5. Check for special features (hyperlinks, images, videos)
6. Generate HTML with absolute positioning

### 3. Relationship Resolution

```python
# PPTX files store media references in relationship files
# Pattern: ppt/slides/_rels/slide1.xml.rels
# Links shapes to images/videos/charts via rId (relationship IDs)

def get_relationships(rels_path):
    if rels_path in self.rels_cache:  # Always cache!
        return self.rels_cache[rels_path]
    # Parse XML, cache result
```

### 4. Color Handling

PowerPoint uses multiple color systems:
- **RGB Colors**: `<a:srgbClr val="FF5733"/>` → #FF5733
- **Theme Colors**: `<a:schemeClr val="accent1"/>` → Map to `self.theme_colors`
- **Gradients**: Multiple `<a:gs>` stops with positions

### 5. Chart.js Integration

`ChartExtractor` writes the Chart.js config into `<canvas data-chart-config>`. `viewer/viewer.js` calls `drawChart()` when the slide first opens, shows the same data as a table if that returns null or fails, and adds a **View data** button to each chart. Anything the drawing shortens or leaves out must be in that table; axis titles carry the units and are listed under its caption (`axis_titles()`). `drawChart()` is in `viewer/chart_labels.js`; `bundle.py` puts it in front of `viewer.js`. Numbers follow the deck's format through `number_format.py` (tables) and `showNumber()` (drawing); `tests/test_number_format.py` keeps the two alike. Its rules, in order: numbers are whole or left out; the plot keeps at least 35% of the canvas; Chart.js places axis names and the legend, long ones end in `…`; value labels are drawn on the finished plot and never change it. Each chart group is read through its own axes (`_axes()`). The main pair is the one whose category axis is not deleted, otherwise the first pair in `c:plotArea`; group order never decides it (`_main_group()`). A second value axis that the deck shows is `y1`, or `x1` at the top when the bars are horizontal; a deleted one shares the main scale. Do not add special cases for other combinations: `_has_unclear_axes()` turns them into a table and a warning. Do not add layout loops that try to show every label. `tests/test_chart_labels.py` runs it with the vendored Chart.js and needs Node.js (skipped without it).

**Supported chart types:**
- Bar (2D/3D) → `barChart`
- Line (2D/3D) → `lineChart`
- Pie/Doughnut → `pieChart`, `doughnutChart`
- Area, Scatter, Radar, Bubble
- Stock, Surface, Pie-of-pie → table only (`_table_config()`)

## Phase 2 Features (Current Implementation)

### Fully Implemented ✅
- Text formatting (fonts, colors, bold, italic, underline)
- Shape positioning (pixel-accurate with absolute positioning)
- Images (original files, never resampled)
- Tables (borders, cell colors, text formatting)
- Hyperlinks (text and shape level)
- Videos & Audio (HTML5 players)
- Backgrounds (solid and gradient)
- **Charts** → Chart.js rendering
- **Custom Shapes** → SVG path conversion
- **SmartArt** → saved drawing part, or a text list without one
- **Animations** → CSS keyframes, started by the viewer
- **Shadows/Reflections** → CSS box-shadow, drop-shadow, box-reflect

### Known Limitations ⚠️
- Custom fonts: Fall back to web-safe fonts
- Complex 3D effects: Not preserved
- Table styles that PowerPoint keeps outside the file: only the Medium Style 2 family is built in
- Macros/VBA: Never supported

## Development Guidelines

### Adding New Features

1. **Create a new module** for complex features (e.g., `new_feature.py`)
2. **Add logging** using `self.logger.info/warning/error`
3. **Implement graceful degradation** with try/except
4. **Update statistics** in `ConversionLogger` if trackable
5. **Document** in both SKILL.md and README.md

### Error Handling Levels

```python
# INFO: Normal operation
self.logger.info("Processing slide 5...")

# WARNING: Feature failed, conversion continues
self.logger.warning('{name} may not play in browsers. MP4 or MP3 is safest.', name=name)

# ERROR: Element processing failed, slide continues
self.logger.error("Shape processing error", exception=e)

# CRITICAL: Conversion must stop
self.logger.critical("PPTX file corrupted")
```

Messages are English templates with `{name}` values, never f-strings. Add the Korean version to `messages.py`; `tests/test_messages.py` checks it. Text on the site has a `data-t` key in `index.html` and its Korean version in `docs/strings.js`.

### Code Style Notes

- **Comments in Korean** (per project standard)
- **Docstrings in English or Korean**
- **Variable names in English**
- Use type hints: `def method(arg: str) -> Dict:`

## Common Pitfalls

1. **Forgetting to rebuild the site**
   - `docs/converter.zip` is a copy of `scripts/`. Run `python tools/build_site.py`

2. **Forgetting namespace prefixes in XPath**
   ```python
   shape.find('.//a:rPr', self.ns)  # Required!
   ```

3. **Not caching relationship files**
   - PPTX files have many relationships
   - Always check `self.rels_cache` first

4. **Hardcoding paths in HTML**
   - Use relative paths: `assets/image1.png`
   - Never absolute paths

5. **Assuming all elements exist**
   - PowerPoint XML is sparse (missing = default)
   - Always use `.get()` or `find()` with None checks

## Output Structure

```
output-directory/
├── <deck>.html, <deck>.css, <deck>.js
├── <deck>.single.html             # With --single-file
├── <deck>_report.md               # Statistics and warnings
├── conversion.log                 # Detailed logs
├── chart.umd.js                   # When the deck has charts
├── assets/                        # Original pictures, videos, audio
└── fonts/                         # Only for decks with ppt/fontTable.xml
```

## When Making Changes

1. **Read architecture.md first** - Has detailed Korean documentation
2. **Test with diverse presentations** - Different shapes, charts, layouts
3. **Check conversion.log** - Warnings indicate partial failures
4. **Verify browser compatibility** - Test in Chrome, Firefox, Safari
5. **Update statistics tracking** - Add counters in `ConversionLogger`

## Dependencies

- **fonttools** (4.38.0+): Converts fonts listed in ppt/fontTable.xml, imported only when needed
- Development only (`requirements-dev.txt`): pytest, python-pptx

Chart.js 4.4.1 is vendored in `scripts/viewer/chart.umd.js` and copied next to the output.

## Python Version

Requires Python 3.7+. Uses standard library heavily (zipfile, xml.etree, pathlib).
