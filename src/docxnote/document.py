"""Public document facade for traversal, comment operations, and serialization."""

from __future__ import annotations

from datetime import datetime
import os
from types import TracebackType
from typing import IO

from ._engine.index import DocumentEngine
from ._package.archive import DocxPackage
from .views import Cell, Comment, Paragraph, Table


class DocxDocument:
    """A thread-safe DOCX document backed by a canonical structural index.

    Use ``parse`` to load DOCX ``bytes``, or ``open`` (ideally as a context
    manager) to work directly with a file path or seekable binary stream without
    buffering untouched media parts in memory.
    """

    __slots__ = ("_engine",)

    def __init__(self, zip_data: bytes) -> None:
        self._engine = DocumentEngine(DocxPackage(zip_data))

    @classmethod
    def _from_package(cls, package: DocxPackage) -> DocxDocument:
        document = cls.__new__(cls)
        document._engine = DocumentEngine(package)
        return document

    @classmethod
    def parse(cls, docx_bytes: bytes, *, keep_comments: bool = False) -> DocxDocument:
        """Load DOCX bytes, stripping existing comments unless requested otherwise."""
        document = cls(docx_bytes)
        document._engine.load(keep_comments=keep_comments)
        return document

    @classmethod
    def open(
        cls,
        source: str | os.PathLike[str] | IO[bytes],
        *,
        keep_comments: bool = False,
    ) -> DocxDocument:
        """Open a DOCX file path or seekable binary stream.

        Untouched archive entries remain on disk or in the stream until ``save``
        or ``render`` is called. Use as a context manager or call ``close()``
        when opening from a file path. Caller-supplied streams are not closed.
        """
        package = DocxPackage.from_source(source)
        document = cls._from_package(package)
        try:
            document._engine.load(keep_comments=keep_comments)
        except Exception:
            package.close()
            raise
        return document

    @property
    def blocks(self) -> tuple[Paragraph | Table, ...]:
        """Cached tuple of addressable body blocks in document order."""
        return self._engine.blocks()

    @property
    def paragraphs(self) -> tuple[Paragraph, ...]:
        """Cached tuple of all paragraphs in document order, including tables."""
        return self._engine.paragraphs()

    def add_comment(
        self, text: str, author: str = "docxnote", *, date: datetime | None = None
    ) -> int:
        """Store an unanchored comment body and return its ID.

        Prefer ``Paragraph.comment`` to create a body and its paragraph anchors.
        ``date=None`` uses the current timezone-aware local time.
        """
        return self._engine.add_comment(text, author, date)

    def comments(self) -> tuple[Comment, ...]:
        """Read anchored comments in document order.

        UnsupportedCommentRangeError propagates for cross-paragraph or unpaired
        anchors; parsing and rendering do not require reading these range views.
        """
        return self._engine.all_comments()

    def resolve(self, path: str) -> Paragraph | Table | Cell | Comment:
        """Resolve a canonical address to its view.

        Invalid syntax/structure raises ValueError; missing objects raise
        LookupError. A comment suffix requires a supported paragraph range.
        """
        return self._engine.resolve(path)

    def render(self) -> bytes:
        """Flush pending anchors and serialize a consistent snapshot to DOCX bytes."""
        return self._engine.render()

    def save(self, target: str | os.PathLike[str] | IO[bytes]) -> None:
        """Flush pending anchors and stream the updated DOCX to a path or binary stream.

        Saving back to the same file path opened with ``open()`` writes atomically
        via a sibling temporary file and reopens the archive handle.
        """
        self._engine.save(target)

    def close(self) -> None:
        """Close the underlying archive handle (safe to call multiple times)."""
        self._engine.close()

    def __enter__(self) -> DocxDocument:
        return self

    def __exit__(
        self,
        exc_type: type[BaseException] | None,
        exc: BaseException | None,
        tb: TracebackType | None,
    ) -> None:
        self.close()
