<h1 align="center">Docxnote</h1>

<p align="center">
  <a href="https://www.python.org/downloads/"><img src="https://img.shields.io/badge/python-3.12+-blue.svg?style=for-the-badge&logo=python" alt="Python 3.12+"></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-Apache%202.0-blue.svg?style=for-the-badge" alt="License: Apache 2.0"></a>
  <a href="https://pypi.org/project/docxnote/"><img src="https://img.shields.io/pypi/v/docxnote.svg?style=for-the-badge&logo=pypi&logoColor=white&label=pypi" alt="PyPI version"></a>
  <a href="https://github.com/touken928/docxnote/stargazers"><img src="https://img.shields.io/github/stars/touken928/docxnote?style=for-the-badge&color=yellow&logo=github" alt="GitHub stars"></a>
</p>

<p align="center">
  Read and add Word comments using plain paragraph text and character offsets.
  Runtime dependency: <code>lxml</code>.
</p>

<p align="center">
  <a href="docs/README_zh.md">简体中文</a> · <a href="#api-reference">API Reference</a> · <a href="#development">Development</a>
</p>

## Installation

```bash
pip install docxnote
# or with uv:
uv add docxnote
```

## Quick start

```python
from docxnote import DocxDocument

with DocxDocument.open("input.docx", keep_comments=True) as doc:
    for paragraph in doc.paragraphs:
        if paragraph.text:
            paragraph.comment("Please review this wording", author="reviewer")
            break
    doc.save("reviewed.docx")
```

For in-memory bytes, use `DocxDocument.parse(data, keep_comments=True)` and `doc.render()`.

## API reference

### `DocxDocument`

| Member | Returns | Description |
| --- | --- | --- |
| `DocxDocument.open(source, *, keep_comments=False)` | `DocxDocument` | Open a file path (`str \| PathLike`) or seekable binary stream (`IO[bytes]`). Supports `with` context manager; untouched media stays on disk/stream until save/render. |
| `DocxDocument.parse(docx_bytes, *, keep_comments=False)` | `DocxDocument` | Load DOCX from in-memory `bytes`. |
| `doc.blocks` | `tuple[Paragraph \| Table, ...]` | Cached body blocks in document order (expanding `w:sdt` content controls in place). |
| `doc.paragraphs` | `tuple[Paragraph, ...]` | Cached document-order paragraphs including tables, nested tables, and content controls (merged cells visited once). |
| `doc.resolve(path)` | `Paragraph \| Table \| Cell \| Comment` | Look up a canonical view by path. Raises `ValueError` on invalid syntax/structure, `LookupError` if missing. |
| `doc.comments()` | `tuple[Comment, ...]` | All anchored comments in document order. Flushes pending anchors first. |
| `doc.add_comment(text, author="docxnote", *, date=None)` | `int` | Store an unanchored comment body and return its ID (excluded from `doc.comments()`). |
| `doc.save(target)` | `None` | Flush pending anchors and stream output to a file path or writable `IO[bytes]`. In-place path saves replace atomically and reopen the archive handle. |
| `doc.render()` | `bytes` | Flush pending anchors and return serialized DOCX `bytes`. |
| `doc.close()` | `None` | Close the archive handle (idempotent; never closes caller-supplied streams). |

### `Paragraph`

| Member | Returns | Description |
| --- | --- | --- |
| `paragraph.path` | `str` | Canonical address (e.g. `"p:0"`, `"t:0/r:1/c:2/p:0"`). |
| `paragraph.text` | `str` | Host-paragraph plain text including `\n`, `\t`, hyperlinks, and inline controls. |
| `paragraph.comment(text, start=0, end=None, *, author="docxnote", date=None)` | `Comment` | Anchor a comment to Python slice `[start, end)` of `paragraph.text`. Raises `ValueError` if the paragraph has no runs. |
| `paragraph.comments` | `tuple[Comment, ...]` | Anchored comments on this paragraph in `commentRangeStart` XML order (outer before inner). |

### `Comment`

Frozen dataclass (`from docxnote import Comment`):

| Field | Type | Description |
| --- | --- | --- |
| `paragraph` | `Paragraph` | Owning paragraph (`comment.paragraph.text[c.start:c.end]` gives annotated text). |
| `path` | `str` | Addressable comment path (`"<paragraph_path>#<id>"`). |
| `start`, `end` | `int` | Half-open `[start, end)` character offsets in `paragraph.text`. |
| `text`, `author` | `str` | Comment body and author. |
| `date` | `datetime \| None` | Parsed `w:date` preserving source timezone (`None` if missing/blank/invalid). |

### `Table` and `Cell`

| Member | Returns | Description |
| --- | --- | --- |
| `table.path` | `str` | Canonical table address (e.g. `"t:0"`, `"t:0/r:0/c:1/t:0"`). |
| `table.shape` | `tuple[int, int]` | Logical `(rows, cols)` from `tblGrid` (including omitted lanes). |
| `table[row, col]` | `Cell` | Origin `Cell` for merged regions, or synthetic empty `Cell` for `gridBefore`/`gridAfter` lanes. |
| `cell.path` | `str` | Merge-origin address (e.g. `"t:0/r:1/c:2"`). |
| `cell.blocks` | `tuple[Paragraph \| Table, ...]` | Cached blocks inside the cell (`()` for synthetic empty cells). |
| `cell.bounds` | `tuple[int, int, int, int]` | Half-open `(top, left, bottom, right)` logical coordinates. |

## Paths

Every `Paragraph`, `Table`, `Cell`, and `Comment` has a strict canonical `path` (zero-based, paragraphs and tables counted separately, no extra whitespace or empty slashes):

- `p:N` / `t:N` — Nth paragraph or table at the current level
- `t:N/r:R/c:C` — cell at `(R, C)` (merged coordinates resolve to the origin cell)
- `t:N/r:R/c:C/p:M` — paragraph inside a cell (recurses for nested tables)
- `<paragraph_path>#<id>` — comment with Word `w:id` on that paragraph

```python
para = doc.resolve("p:0")
cell = doc.resolve("t:0/r:1/c:2")
comment = doc.resolve("t:0/r:1/c:2/p:0#3")
```

Within a document, `Paragraph`, `Table`, and `Cell` views are canonical singletons (`doc.resolve(p.path) is p`).

## Behavior & limits

- **Comment preservation**: `keep_comments=False` (default) strips existing anchors, comments part, and its `.rels`. `keep_comments=True` preserves existing comment XML verbatim, keeps custom comment part paths and relationships, and allocates new IDs after the existing max.
- **Slices & dates**: `paragraph.comment()` follows Python slice semantics (reversed ranges collapse to zero-length at normalized `start`). New comments store UTC (`…Z`) timestamps; naive `datetime` is treated as UTC, and `date=None` uses timezone-aware local time.
- **Text boxes**: Embedded text boxes inside runs are preserved on save/render but excluded from `paragraph.text`, offsets, `blocks`, and `paragraphs`.
- **Single-paragraph scope**: `paragraph.comments`, `doc.comments()`, and `doc.resolve("...#id")` raise `UnsupportedCommentRangeError` (a `ValueError` subclass) on cross-paragraph or unclosed ranges. `parse()`, `open()`, `render()`, and `save()` pass such XML through unchanged.
- **ZIP & streaming**: `save()` streams large untouched entries in chunks and preserves `compress_type` (keeping `ZIP_STORED` for precompressed media).
- **Thread safety**: A single `DocxDocument` serializes access with an internal lock; cached tuples (`blocks`, `paragraphs`) and immutable fields (`path`, `shape`, `bounds`) are safe to read concurrently. Use separate instances for parallel CPU work.

## Development

```bash
uv sync --dev
uv run pytest
uv run pre-commit run --all-files
```

Repository guidelines are in [AGENTS.md](AGENTS.md).
