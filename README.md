# PPTX → Editable HTML

Convert PowerPoint decks into a structured JSON model + rendered HTML, suitable
for building an AI-driven presentation editor.

## Architecture

```
PPTX ──extract──► JSON model ──render──► HTML per slide
                  (AI reads/edits)       (human sees)
                       │
                       └──serialize──► PPTX (export, TODO)
```

The JSON model is the source of truth. HTML is a deterministic view.
Every HTML element carries `data-shape-id`, `data-run-id` so edits in either
layer map back to the model.

## Layout

```
src/
  extract.py       PPTX → JSON model
  render_html.py   JSON → per-slide HTML + index
  schema.py        Typed schema of the JSON model
  main.py          CLI: convert a .pptx to out/<deck>/
out/
  <deck_name>/
    model.json        the full structured model
    media/            extracted images
    slide_01.html     per-slide rendered HTML
    slide_02.html
    ...
    index.html        navigation + thumbnails
    styles.css        shared styles
```

## Usage

```bash
source .venv/bin/activate
python -m src.main path/to/deck.pptx
open out/<deck_name>/index.html
```
