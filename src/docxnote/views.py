"""Public document views: Paragraph, Table, Cell, and Comment."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from typing import TYPE_CHECKING

from lxml import etree

from ._xml.anchors import UnsupportedCommentRangeError

__all__ = [
    "Cell",
    "Comment",
    "Paragraph",
    "Table",
    "UnsupportedCommentRangeError",
]

if TYPE_CHECKING:
    from ._engine.index import DocumentEngine


@dataclass(frozen=True, slots=True)
class Comment:
    """An immutable snapshot of a comment attached to a paragraph.

    ``start`` and ``end`` are half-open offsets in ``paragraph.text``. The path
    ends in the stable Word comment ID, e.g. ``t:0/r:0/c:0/p:0#3``.
    ``text`` is plain text with newlines between comment paragraphs. ``date``
    is None for a missing, blank, or invalid source w:date attribute; valid
    source timestamps retain their timezone information, if present.
    """

    paragraph: Paragraph
    path: str
    start: int
    end: int
    text: str
    author: str
    date: datetime | None


class Paragraph:
    """Canonical host-paragraph view; embedded text boxes have separate coordinates."""

    __slots__ = ("_element", "_engine", "_has_runs", "_path", "_text")

    def __init__(
        self, element: etree._Element, engine: DocumentEngine, path: str
    ) -> None:
        self._element = element
        self._engine = engine
        self._path = path
        self._text: str | None = None
        self._has_runs: bool | None = None

    @property
    def path(self) -> str:
        """The canonical address of this paragraph, e.g. ``p:0`` or ``t:0/r:1/c:2/p:0``."""
        return self._path

    @property
    def text(self) -> str:
        """Read host-paragraph text, tabs, and line breaks."""
        text = self._text
        if text is not None:
            return text
        return self._engine.paragraph_text(self)

    def comment(
        self,
        text: str,
        start: int = 0,
        end: int | None = None,
        *,
        author: str = "docxnote",
        date: datetime | None = None,
    ) -> Comment:
        """Add a comment anchored to a normalized Python-slice text range.

        Reversed ranges collapse at the normalized start. ``date=None`` uses
        the current timezone-aware local time. Paragraphs without runs raise
        ValueError before allocating a comment record.
        """
        return self._engine.add_paragraph_comment(self, text, start, end, author, date)

    @property
    def comments(self) -> tuple[Comment, ...]:
        """Read current comments in start-marker order, with outer ranges first.

        Cross-paragraph or unpaired anchors raise UnsupportedCommentRangeError.
        """
        return self._engine.paragraph_comments(self)


class Cell:
    """Canonical merge-origin cell, or a synthetic empty cell for an omitted coordinate."""

    __slots__ = (
        "_blocks",
        "_col",
        "_colspan",
        "_element",
        "_engine",
        "_path",
        "_row",
        "_rowspan",
    )

    def __init__(
        self,
        element: etree._Element | None,
        engine: DocumentEngine,
        row: int,
        col: int,
        colspan: int,
        rowspan: int,
        path: str,
    ) -> None:
        self._element = element
        self._engine = engine
        self._row = row
        self._col = col
        self._colspan = colspan
        self._rowspan = rowspan
        self._path = path
        self._blocks: tuple[Paragraph | Table, ...] | None = (
            () if element is None else None
        )

    @property
    def path(self) -> str:
        """The address of the merge origin, such as ``t:0/r:1/c:2``."""
        return self._path

    @property
    def blocks(self) -> tuple[Paragraph | Table, ...]:
        """Cached tuple of paragraphs and nested tables inside this cell."""
        blocks = self._blocks
        if blocks is not None:
            return blocks
        return self._engine.cell_blocks(self)

    @property
    def bounds(self) -> tuple[int, int, int, int]:
        """Half-open ``(top, left, bottom, right)`` logical coordinates."""
        return (
            self._row,
            self._col,
            self._row + self._rowspan,
            self._col + self._colspan,
        )


class Table:
    """Canonical table whose merged coordinates refer to their origin Cell."""

    __slots__ = ("_matrix", "_path")

    def __init__(self, path: str, matrix: tuple[tuple[Cell, ...], ...]) -> None:
        self._path = path
        self._matrix = matrix

    @property
    def path(self) -> str:
        """The address of this table, such as ``t:0/r:1/c:2/t:0``."""
        return self._path

    @property
    def shape(self) -> tuple[int, int]:
        """Logical ``(rows, columns)``, including omitted cell lanes."""
        return len(self._matrix), len(self._matrix[0]) if self._matrix else 0

    def __getitem__(self, key: tuple[int, int]) -> Cell:
        row, col = key
        if not (0 <= row < len(self._matrix) and 0 <= col < len(self._matrix[row])):
            raise IndexError(
                f"cell ({row}, {col}) out of bounds for table {self.shape}"
            )
        return self._matrix[row][col]
