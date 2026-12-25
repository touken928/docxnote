# Repository Guidelines

## Project Structure & Module Organization

- `src/docxnote/`: public document/view facades (`document.py`, `views.py`), compatibility namespace export (`namespaces.py`), and internal packages `_engine/`, `_package/`, and `_xml/`.
- `tests/`: pytest suites grouped by behavior into `comments/`, `document/`, `package/`, `tables/`, and `text/`. Shared generators live in `tests/support/`; DOCX inputs are generated with `python-docx`, not stored as assets.
- `docs/`: Chinese README (`docs/README_zh.md`). Root `README.md` and `docs/README_zh.md` provide installation, minimal examples, and the authoritative English/Chinese API references.

## Build, Test, and Development Commands

Use Python 3.12+ and `uv`; keep `pyproject.toml` and `uv.lock` synchronized.

```bash
uv sync --dev                           # Install development dependencies
uv run pre-commit install               # Enable commit hooks
uv run pytest tests/comments/ -q        # Run an affected behavior domain
uv run pytest                          # Run the complete suite
uv run pre-commit run --all-files       # Check lockfile, Ruff, ty, and tests
uv run pytest --cov=docxnote --cov-report=term-missing
uv build                               # Build wheel and source distribution
```

Run both full pytest and pre-commit checks before committing.

## Coding Style & Architecture

Use four-space indentation, `snake_case` functions/modules, and `PascalCase` classes. Follow Ruff lint/format and ty checks configured in `.pre-commit-config.yaml`.

Keep patches focused. Expose text views and high-level objects; encapsulate Word runs and XML internally. Hold the document engine's lock at public boundaries when accessing shared XML, caches, or comment state. Comment offsets must remain `[start, end)` in `paragraph.text`. With `keep_comments=True`, preserve existing comment metadata, part paths, and package relationships.

### Module Boundaries

Underscore-prefixed packages, modules, and attributes are internal. Maintain an acyclic import graph without deferred view imports.

| Module | Required responsibility |
| --- | --- |
| `document.py` | Public `DocxDocument` facade delegating to `DocumentEngine`. |
| `views.py` | Thin public views (`Paragraph`, `Table`, `Cell`, `Comment`) and `UnsupportedCommentRangeError`; hold no mutable storage beyond immutable/cached handles. |
| `_engine/index.py` | `DocumentEngine`: own shared XML roots, `threading.Lock`, canonical view/structure caches, strict path resolution, and deferred per-paragraph anchor flush queue. |
| `_engine/comments.py` | `CommentStore`: own IDs, ordered records, metadata, live preserved `<w:comments>` root, and cached serialization; do not manage anchors or ZIP paths. |
| `_engine/paths.py` | Strict canonical path parsing and construction; leave structural validation and object lookup to `DocumentEngine`. |
| `_package/archive.py` | Handle ZIP parts (from bytes, file paths, or binary streams), chunked streaming copy, atomic in-place save, compression preservation for untouched/precompressed entries, comment part paths, relationships, and content types; do not interpret paragraph text or anchors. |
| `_xml/tags.py` | Precomputed OOXML Clark-notation tag constants and `XMLParser(collect_ids=False)`. |
| `_xml/blocks.py` | Transparent `w:sdt` block traversal. |
| `_xml/tables.py` | Single-pass Clark-tag table grid and merge parsing into `CellRegion` matrices. |
| `_xml/text.py` | Host-paragraph text extraction, zero-allocation `run_text_length`, and single-pass multi-boundary run splitting. |
| `_xml/anchors.py` | Single-pass comment range reading, batch $O(R + M \log M)$ anchor flushing, and single-pass C-level marker stripping. |

Keep `__init__.py` limited to public exports. Import internal dependencies from their defining modules, never through the package entry point. Preserve the `namespaces.NS` compatibility import. Use `TYPE_CHECKING` in `views.py` for `DocumentEngine`.

### State, Locking, and Caches

- Use one `DocumentEngine` and one non-reentrant `threading.Lock` per document. Public entry points acquire `_lock` once and call internal underscore helpers that never re-acquire it, preventing deadlocks structurally.
- Cache canonical `Paragraph`, `Table`, and `Cell` instances, container element lists, block tuples, `doc.paragraphs`, and `path -> view` lookups inside `DocumentEngine`. Once materialized, immutable tuples (`doc.blocks`, `doc.paragraphs`, `cell.blocks`) and attributes (`path`, `shape`, `bounds`, cached `paragraph.text`) are safe to read without holding the lock.
- Cache `paragraph.text` and `has_runs` together in one pass only while supported mutations preserve visible text. Before introducing text editing, implement shared cache invalidation.

### Text, Comments, Tables, and Paths

- Match OOXML WordprocessingML (`w:`) tags using precomputed Clark-notation constants in `_xml/tags.py`; skip non-text metadata containers (`w:pPr`, `w:sdtPr`, bookmarks, etc.) during inline traversal. Treat `w:r` as traversal leaves so embedded text boxes cannot affect host-paragraph coordinates. Retain descendant-paragraph extraction for comment bodies.
- Validate `has_runs`, normalize slices, allocate comment IDs, and queue `PendingAnchor` entries within one locked operation in `DocumentEngine.add_paragraph_comment()`. Flush dirty paragraphs in a single $O(R + M \log M)$ pass before reading comment ranges or rendering. Preserve the distinct contract of `DocxDocument.add_comment()`.
- Keep the live `<w:comments>` root in `CommentStore` and cache serialized bytes until mutation so `render()` avoids deep-copying preserved comments. Missing or invalid dates must remain `None` in views without changing source attributes.
- Reject cross-paragraph or unpaired anchors only when reading range views. Parsing and rendering must remain able to preserve such XML. Preserve resolved comment part paths and relationships when keeping comments; remove the old comment part's own relationships when stripping them.
- Preserve `compress_type` (and `ZIP_STORED` for precompressed media formats) on untouched ZIP entries during `render()` and `save()`. Stream large untouched entries in chunks; handle in-place path saves via atomic sibling temp-file replacement and reopen the archive handle. Never close caller-supplied stream objects in `close()`.
- Parse table properties in a single pass into `CellRegion` data before constructing canonical `Cell` views. Share one `Cell` per merged origin across the immutable matrix; represent omitted coordinates as synthetic empty cells.
- Enforce strict canonical path strings without extraneous whitespace or empty slash fragments.

### Names and Source Documentation

Use English source docstrings and comments. Explain contracts and reasons for non-obvious preservation, traversal, and locking behavior; avoid comments that merely restate code. Initialize internal state explicitly rather than masking incomplete initialization with `getattr` fallbacks.

## Testing Guidelines

Name files `test_*.py` and functions `test_*`. Place new tests in the closest behavior domain, not the test root. Keep reusable DOCX and ZIP builders in `tests/support/`, never in an individual suite. New features and behavior changes require coverage; reproduce bugs with failing regression tests before fixing them.

Prioritize partial/batched ranges, hyperlinks, content controls, text boxes, merged/nested tables, comment preservation/stripping, and media compression preservation. Verify render/reparse behavior and package relationships/content types where relevant. See `tests/README.md` for coverage and commands.

## Documentation Maintenance

Update both README languages (`README.md` and `docs/README_zh.md`) for public API or behavior changes, and `tests/README.md` for test-layout/command changes. Keep installation and quick-start examples minimal and API methods under their objects. Preserve navigation links and moved-section anchors. Retain README badges and centered H1 titles.

Maintain internal architecture as enforceable rules in this `AGENTS.md`, not as separate architecture documents under `docs/`. Keep user-facing references focused on public interfaces and behavior.

## Commit & Pull Request Guidelines

Follow history's concise imperative subjects, e.g. `Fix comment preservation`; no mandatory prefix. PRs should explain the problem, resulting behavior, regression coverage, validation results, and relevant issues. Include synchronized documentation.

For releases, update the project version and push a matching `v*` tag; `.github/workflows/publish.yml` publishes through PyPI Trusted Publishing.
