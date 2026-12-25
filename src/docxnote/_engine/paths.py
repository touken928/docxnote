"""Strict canonical string addresses for document blocks, cells, and comments.

Paragraph/table indices are counted independently within their parent. A cell
uses its merge-origin row and column, e.g. ``t:0/r:1/c:2/p:0``. A ``#N`` suffix
addresses Word comment ID N on that paragraph.
"""

from __future__ import annotations

SEP = "/"
COMMENT_SEP = "#"

_SEGMENT_KINDS = frozenset(("p", "t", "r", "c"))


def build_segment(kind: str, index: int) -> str:
    """Build a canonical segment such as ``p:3``."""
    if kind not in _SEGMENT_KINDS:
        raise ValueError(f"invalid segment kind: {kind!r}")
    if index < 0:
        raise ValueError(f"segment index must be >= 0, got {index}")
    return f"{kind}:{index}"


def join_path(*parts: str) -> str:
    """Join nonempty path fragments with slashes."""
    return SEP.join(part for part in parts if part)


def comment_path(paragraph_path: str, comment_id: int) -> str:
    """Append a nonnegative Word comment ID to a paragraph address."""
    if comment_id < 0:
        raise ValueError(f"comment_id must be >= 0, got {comment_id}")
    return f"{paragraph_path}{COMMENT_SEP}{comment_id}"


def _parse_nonnegative_int(raw: str, label: str) -> int:
    if not raw or not (raw.isascii() and raw.isdigit()):
        raise ValueError(f"invalid {label}: {raw!r}")
    return int(raw)


def parse_path(path: str) -> tuple[list[tuple[str, int]], int | None]:
    """Parse a strict canonical address into ``(segments, comment_id)``.

    Extraneous whitespace, empty slash fragments, and signed integers are rejected.
    """
    if not isinstance(path, str):
        raise TypeError("path must be a str")
    if not path:
        raise ValueError("path is empty")

    raw = path
    comment_id: int | None = None
    if COMMENT_SEP in raw:
        raw, cid_str = raw.split(COMMENT_SEP, 1)
        if not cid_str:
            raise ValueError(f"missing comment id after '#': {path!r}")
        comment_id = _parse_nonnegative_int(cid_str, "comment id")

    if not raw:
        raise ValueError(f"path has no segments: {path!r}")

    segments: list[tuple[str, int]] = []
    for part in raw.split(SEP):
        if ":" not in part:
            raise ValueError(f"invalid path segment: {part!r}")
        kind, idx_str = part.split(":", 1)
        if kind not in _SEGMENT_KINDS:
            raise ValueError(f"invalid segment kind: {kind!r}")
        segments.append((kind, _parse_nonnegative_int(idx_str, "segment index")))

    return segments, comment_id
