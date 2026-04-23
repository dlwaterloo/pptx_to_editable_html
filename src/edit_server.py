"""
Local edit server: bridges viewer edits to the PPTX applier.

The viewer sends `text-edited` postMessages when the user commits an edit.
This tiny HTTP server accepts those edits over POST /api/edit, updates the
in-memory Deck model, re-applies to a patched .pptx, and regenerates the
HTML so reloading the viewer keeps the user's change.

Run:
    python -m src.edit_server <pptx> <out_dir> [--port 8000]

Then open http://localhost:8000/ in your browser.

Keep the server simple: one process, in-memory Deck, on-disk .pptx and
model.json kept in sync after every edit. Not a production deployment, but
enough to prove the "AI and human edits persist back to PPTX" loop.
"""

from __future__ import annotations

import argparse
import json
import sys
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse

from .apply import apply_deck_edits, load_deck_from_json
from .render_html import render_deck
from .schema import to_jsonable


STATE = {
    "source_pptx": None,   # Path to original .pptx (never mutated)
    "out_dir": None,       # Path to the built viewer output directory
    "deck": None,          # In-memory Deck dataclass (mutated on edit)
    "edited_pptx": None,   # Path to the applier's output .pptx
    "lock": threading.Lock(),
    "write_counter": 0,    # Monotonic; used to coalesce rapid edits
}


def _find_run(deck, run_id: str):
    """Return (slide, shape, paragraph, run) for the given run id, or None."""
    for slide in deck.slides:
        r = _walk_shapes_for_run(slide.shapes, run_id)
        if r is not None:
            shape, para, run = r
            return slide, shape, para, run
    return None


def _walk_shapes_for_run(shapes, run_id):
    for sh in shapes:
        if sh.text is not None:
            for para in sh.text.paragraphs:
                for run in para.runs:
                    if run.id == run_id:
                        return sh, para, run
        if sh.children:
            r = _walk_shapes_for_run(sh.children, run_id)
            if r is not None:
                return r
    return None


def _persist_changes():
    """Write model.json, regenerate HTML, and re-apply to patched .pptx.

    Called inside STATE['lock']. Heavier steps (applier + render_deck) can
    take a few seconds, so callers should run this on a worker thread when
    serving interactive edits.
    """
    deck = STATE["deck"]
    out_dir: Path = STATE["out_dir"]

    # 1. Update model.json on disk so reloads see the new text.
    (out_dir / "model.json").write_text(json.dumps(to_jsonable(deck), indent=2))

    # 2. Regenerate viewer HTML (preserves existing PNGs — PNGs are still
    #    authoritative for fidelity; the overlay text will reflect the edit).
    has_fidelity = (out_dir / "renders").exists()
    render_deck(deck, out_dir, has_fidelity=has_fidelity)

    # 3. Re-apply edits to the source .pptx so the exported file is current.
    apply_deck_edits(STATE["source_pptx"], deck, STATE["edited_pptx"])


class EditHandler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        # Quieter logging — only show actions
        if "api" in (args[0] if args else ""):
            sys.stdout.write("[edit-server] %s\n" % (fmt % args))

    # ---- static file serving ---------------------------------------------

    def _serve_static(self, rel: str) -> bool:
        # Normalize and guard against traversal
        out_dir: Path = STATE["out_dir"]
        if rel in ("", "/"):
            rel = "/index.html"
        target = (out_dir / rel.lstrip("/")).resolve()
        try:
            target.relative_to(out_dir.resolve())
        except ValueError:
            self.send_error(403)
            return True
        if not target.exists() or not target.is_file():
            return False
        ext = target.suffix.lower()
        ct = {
            ".html": "text/html; charset=utf-8",
            ".css": "text/css; charset=utf-8",
            ".js": "application/javascript; charset=utf-8",
            ".json": "application/json; charset=utf-8",
            ".png": "image/png",
            ".jpg": "image/jpeg",
            ".jpeg": "image/jpeg",
            ".svg": "image/svg+xml",
            ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
            ".pdf": "application/pdf",
        }.get(ext, "application/octet-stream")
        data = target.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", ct)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-cache")
        self.end_headers()
        self.wfile.write(data)
        return True

    # ---- routing ---------------------------------------------------------

    def do_GET(self):
        path = urlparse(self.path).path
        if path == "/api/status":
            return self._json(200, {
                "source": str(STATE["source_pptx"]),
                "edited_pptx": str(STATE["edited_pptx"]),
                "out_dir": str(STATE["out_dir"]),
                "slide_count": len(STATE["deck"].slides) if STATE["deck"] else 0,
                "writes": STATE["write_counter"],
            })
        if self._serve_static(path):
            return
        self.send_error(404)

    def do_POST(self):
        path = urlparse(self.path).path
        length = int(self.headers.get("Content-Length", "0"))
        body = self.rfile.read(length) if length else b""
        try:
            payload = json.loads(body.decode("utf-8") or "null")
        except Exception:
            return self._json(400, {"error": "invalid json"})

        if path == "/api/edit":
            return self._handle_edit(payload)
        if path == "/api/save":
            return self._handle_save()
        self.send_error(404)

    # ---- handlers --------------------------------------------------------

    def _handle_edit(self, payload):
        """Apply a single text-run edit to the deck and persist.

        Payload:
            { "runId": "run_abc123", "text": "new text" }
        """
        run_id = payload.get("runId")
        new_text = payload.get("text", "")
        if not run_id:
            return self._json(400, {"error": "missing runId"})

        with STATE["lock"]:
            deck = STATE["deck"]
            if deck is None:
                return self._json(500, {"error": "deck not loaded"})
            hit = _find_run(deck, run_id)
            if hit is None:
                return self._json(404, {"error": f"runId {run_id} not found"})
            slide, shape, para, run = hit
            old_text = run.text
            run.text = new_text
            STATE["write_counter"] += 1

        # Persist on a worker thread so the HTTP response is snappy. If
        # another edit arrives while persisting, it will queue on the lock.
        def _worker():
            with STATE["lock"]:
                _persist_changes()

        threading.Thread(target=_worker, daemon=True).start()

        return self._json(200, {
            "ok": True,
            "runId": run_id,
            "slideIndex": slide.index,
            "old_text": old_text,
            "new_text": new_text,
        })

    def _handle_save(self):
        """Force a full persist (useful if the client wants to flush)."""
        with STATE["lock"]:
            _persist_changes()
        return self._json(200, {"ok": True, "edited_pptx": str(STATE["edited_pptx"])})

    # ---- helpers ---------------------------------------------------------

    def _json(self, status, payload):
        body = json.dumps(payload).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Run a local edit server for a built deck.")
    ap.add_argument("pptx", help="path to original .pptx")
    ap.add_argument("out_dir", help="path to the built viewer output directory")
    ap.add_argument("--port", type=int, default=8000)
    args = ap.parse_args(argv)

    out_dir = Path(args.out_dir).resolve()
    src_pptx = Path(args.pptx).resolve()
    model = out_dir / "model.json"
    if not model.exists():
        print(f"error: {model} not found. Run `python -m src.main {args.pptx} --out {args.out_dir}` first.", file=sys.stderr)
        return 2

    print(f"→ loading deck from {model}")
    STATE["source_pptx"] = src_pptx
    STATE["out_dir"] = out_dir
    STATE["deck"] = load_deck_from_json(model)
    # Use a simple ASCII filename so HTTP downloads work even when the source
    # pptx has unicode characters in its name.
    STATE["edited_pptx"] = out_dir / "edited.pptx"

    # Make sure the initial edited.pptx exists (so downloads work immediately).
    if not STATE["edited_pptx"].exists():
        print("→ priming edited.pptx")
        apply_deck_edits(src_pptx, STATE["deck"], STATE["edited_pptx"])

    server = ThreadingHTTPServer(("127.0.0.1", args.port), EditHandler)
    print(f"✓ serving http://127.0.0.1:{args.port}/  (Ctrl-C to stop)")
    print(f"  source pptx:  {src_pptx}")
    print(f"  edited pptx:  {STATE['edited_pptx']}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n→ shutting down")
        server.server_close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
