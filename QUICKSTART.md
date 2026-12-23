# Quick start

To try the converter without installing anything, open the [web version](https://cskwork.github.io/pptx-to-html-updated/) and choose a deck. It is converted in the browser tab and is not uploaded.

## Command line

```bash
git clone https://github.com/cskwork/pptx-to-html-updated.git
cd pptx-to-html-updated
pip install -r requirements.txt
python scripts/convert_pptx_to_html_v2.py docs/demo/sample-deck.pptx output/ --single-file
```

Then open `output/sample-deck.html`, or send `output/sample-deck.single.html` to someone.

## Convert a folder of decks

```bash
for deck in decks/*.pptx; do
  python scripts/convert_pptx_to_html_v2.py "$deck" "output/$(basename "$deck" .pptx)"
done
```

## Check the result

1. The command ends with a summary of slides, charts, tables and media.
2. `<deck>_report.md` lists every element that needs a look, with its slide number.
3. In the viewer, press `O` to see all slides at once and `F` for full screen.

If a command fails with `No module named fontTools`, run `pip install -r requirements.txt` again in the same Python environment.

[README.md](README.md) covers the options, the limits of each feature and troubleshooting.
