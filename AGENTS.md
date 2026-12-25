# Repository Guidelines

## Commands

Use Python 3.12+ and `uv`; keep `pyproject.toml` and `uv.lock` synchronized.

```bash
uv sync --dev
uv run pytest
uv run pre-commit run --all-files
```

Run both full `pytest` and `pre-commit` (lockfile, Ruff, ty) before committing.

## Architecture & Code Rules

- Keep `__init__.py` limited to public exports; underscore-prefixed packages, modules, and attributes are internal. Maintain an acyclic import graph without deferred view imports.
- Use non-reentrant locks per `DocumentEngine`: `_lock` for XML/caches/comments and `_io_lock` for ZIP I/O (`render`/`save`/`close`), strictly ordered `_io_lock` -> `_lock` and releasing `_lock` before ZIP streaming. Keep lock-free fast paths uniform across all immutable cached views (`doc.blocks`, `doc.paragraphs`, `cell.blocks`, `paragraph.text`).
- Treat `w:r` as leaves during host-paragraph traversal so embedded text boxes never affect host coordinates. Comment offsets must remain `[start, end)` in `paragraph.text`; before adding text editing, add cache invalidation for cached paragraph text.
- Preserve existing comment XML, part paths, relationships, and untouched ZIP entry compression when `keep_comments=True` / saving. Only range views reject cross-paragraph or unpaired anchors; parsing and rendering must pass them through. Never close caller-supplied streams in `close()`.
- Write English source docstrings and comments explaining non-obvious invariants rather than restating code.

## Testing

- Generate DOCX fixtures dynamically with `python-docx`; never commit binary `.docx` test assets.
- Keep `tests/behavior/` strictly black-box (import only public `docxnote` symbols + `tests/helpers/`), put internal-module tests in `tests/unit/`, and share reusable builders in `tests/helpers/`.
- Reproduce bugs with failing regression tests before fixing them.

## Documentation & Commits

- Keep `README.md` and `docs/README_zh.md` synchronized for public API or behavior changes; retain badges, centered H1 titles, and minimal quick-start examples.
- Use concise imperative commit subjects (e.g. `Fix comment preservation`); no mandatory prefix. Releases publish to PyPI via `.github/workflows/publish.yml` on matching `v*` tags.
