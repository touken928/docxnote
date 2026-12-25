"""DocumentEngine: single non-reentrant Lock, canonical view cache, and batch anchor queue."""

from __future__ import annotations

import os
from dataclasses import dataclass
from datetime import datetime
from threading import Lock
from typing import IO

from lxml import etree

from .._package.archive import DOCUMENT_PART, DocxPackage
from .._xml.anchors import (
    PendingAnchor,
    collect_comment_ranges,
    flush_comment_anchors,
    strip_comment_markers,
)
from .._xml.blocks import iter_block_elements
from .._xml.tables import CellRegion, parse_table_grid
from .._xml.tags import W_BODY, W_P, XML_PARSER
from .._xml.text import extract_paragraph_text
from ..views import Cell, Comment, Paragraph, Table
from .comments import CommentRecord, CommentStore
from .paths import build_segment, comment_path, join_path, parse_path


@dataclass(frozen=True, slots=True)
class _ContainerElements:
    entries: tuple[tuple[etree._Element, str, int], ...]
    paragraphs: tuple[etree._Element, ...]
    tables: tuple[etree._Element, ...]


class DocumentEngine:
    """Owns shared XML, package, comment store, canonical caches, and locks.

    Locking rules (strictly acyclic):
    - ``_lock`` guards the XML tree, caches, and comment store.
    - ``_io_lock`` serializes ZIP archive I/O and lifecycle (``render``, ``save``,
      ``close``); when both are needed, ``_io_lock`` is always acquired first and
      ``_lock`` is released before streaming ZIP I/O.
    - Immutable cached tuples/strings (``doc.blocks``, ``doc.paragraphs``,
      ``cell.blocks``, ``paragraph.text``) use a uniform lock-free fast path.
    """

    __slots__ = (
        "_all_paragraphs",
        "_anchored_paragraphs",
        "_body",
        "_body_blocks",
        "_comments",
        "_container_blocks",
        "_container_elements",
        "_io_lock",
        "_keep_comments",
        "_lock",
        "_may_have_source_markers",
        "_package",
        "_paragraphs_by_el",
        "_pending_anchors",
        "_root",
        "_tables_by_el",
        "_views_by_path",
    )

    def __init__(self, package: DocxPackage, *, keep_comments: bool) -> None:
        self._lock = Lock()
        self._io_lock = Lock()
        self._package = package
        self._comments = CommentStore()
        self._keep_comments = keep_comments
        self._may_have_source_markers = keep_comments

        self._container_elements: dict[etree._Element, _ContainerElements] = {}
        self._container_blocks: dict[etree._Element, tuple[Paragraph | Table, ...]] = {}
        self._paragraphs_by_el: dict[etree._Element, Paragraph] = {}
        self._tables_by_el: dict[etree._Element, Table] = {}
        self._views_by_path: dict[str, Paragraph | Table | Cell] = {}
        self._body_blocks: tuple[Paragraph | Table, ...] | None = None
        self._all_paragraphs: tuple[Paragraph, ...] | None = None

        self._pending_anchors: dict[etree._Element, list[PendingAnchor]] = {}
        self._anchored_paragraphs: set[etree._Element] = set()

        root = etree.fromstring(self._package.read(DOCUMENT_PART), parser=XML_PARSER)
        self._root: etree._Element = root
        self._body: etree._Element | None = root.find(W_BODY)
        self._package.comments_part = self._package.find_comments_part()
        if keep_comments:
            try:
                data = self._package.read(self._package.comments_part)
            except KeyError:
                return
            self._comments = CommentStore.parse(data)
        else:
            strip_comment_markers(root)

    def blocks(self) -> tuple[Paragraph | Table, ...]:
        cached = self._body_blocks
        if cached is not None:
            return cached
        with self._lock:
            if self._body_blocks is None:
                self._body_blocks = self._blocks_for_container(self._body, "")
            return self._body_blocks

    def paragraphs(self) -> tuple[Paragraph, ...]:
        cached = self._all_paragraphs
        if cached is not None:
            return cached
        with self._lock:
            return self._collect_all_paragraphs()

    def cell_blocks(self, cell: Cell) -> tuple[Paragraph | Table, ...]:
        with self._lock:
            if cell._blocks is None:
                cell._blocks = self._blocks_for_container(cell._element, cell._path)
            return cell._blocks

    def paragraph_text(self, paragraph: Paragraph) -> str:
        with self._lock:
            text, _ = self._ensure_paragraph_text(paragraph)
            return text

    def add_comment(self, text: str, author: str, date: datetime | None) -> int:
        with self._lock:
            return self._comments.create(text, author, date).comment_id

    def add_paragraph_comment(
        self,
        paragraph: Paragraph,
        text: str,
        start: int,
        end: int | None,
        author: str,
        date: datetime | None,
    ) -> Comment:
        with self._lock:
            para_text, has_runs = self._ensure_paragraph_text(paragraph)
            safe_start, safe_end, _ = slice(start, end).indices(len(para_text))
            safe_end = max(safe_end, safe_start)
            if not has_runs:
                raise ValueError(
                    f"Cannot add comment to paragraph '{paragraph._path}': "
                    "paragraph has no text runs"
                )
            record = self._comments.create(text, author, date)
            self._pending_anchors.setdefault(paragraph._element, []).append(
                PendingAnchor(record.comment_id, safe_start, safe_end)
            )
            self._anchored_paragraphs.add(paragraph._element)
            return self._comment_view(paragraph, record, safe_start, safe_end)

    def paragraph_comments(self, paragraph: Paragraph) -> tuple[Comment, ...]:
        with self._lock:
            return self._paragraph_comments(paragraph)

    def all_comments(self) -> tuple[Comment, ...]:
        with self._lock:
            if not self._may_have_source_markers and not self._anchored_paragraphs:
                return ()
            result: list[Comment] = []
            for paragraph in self._collect_all_paragraphs():
                comments = self._paragraph_comments(paragraph)
                if comments:
                    result.extend(comments)
            return tuple(result)

    def resolve(self, path: str) -> Paragraph | Table | Cell | Comment:
        if not isinstance(path, str):
            raise TypeError("path must be a str")
        with self._lock:
            if "#" not in path:
                cached = self._views_by_path.get(path)
                if cached is not None:
                    return cached
            segments, comment_id = parse_path(path)
            current = self._navigate(segments)
            if comment_id is None:
                return current
            if not isinstance(current, Paragraph):
                raise ValueError(  # noqa: TRY004
                    f"comment path must target a paragraph, got {type(current).__name__}"
                )
            return self._resolve_paragraph_comment(current, comment_id)

    def render(self) -> bytes:
        with self._io_lock:
            self._package.ensure_open()
            with self._lock:
                document_xml, comments_xml = self._serialize_parts()
            return self._package.render(
                document_xml,
                comments_xml,
                keep_comments=self._keep_comments,
            )

    def save(self, target: str | os.PathLike[str] | IO[bytes]) -> None:
        with self._io_lock:
            self._package.ensure_open()
            with self._lock:
                document_xml, comments_xml = self._serialize_parts()
            self._package.save(
                target,
                document_xml,
                comments_xml,
                keep_comments=self._keep_comments,
            )

    def close(self) -> None:
        with self._io_lock:
            self._package.close()

    def _serialize_parts(self) -> tuple[bytes, bytes | None]:
        self._flush_all_anchors()
        document_xml = etree.tostring(
            self._root, xml_declaration=True, encoding="UTF-8", standalone=True
        )
        return document_xml, self._comments.render()

    # --- Internal helpers (caller holds self._lock) ---

    def _scan_container(self, container: etree._Element) -> _ContainerElements:
        cached = self._container_elements.get(container)
        if cached is not None:
            return cached
        entries: list[tuple[etree._Element, str, int]] = []
        paragraphs: list[etree._Element] = []
        tables: list[etree._Element] = []
        for element in iter_block_elements(container):
            if element.tag == W_P:
                entries.append((element, "p", len(paragraphs)))
                paragraphs.append(element)
            else:
                entries.append((element, "t", len(tables)))
                tables.append(element)
        result = _ContainerElements(tuple(entries), tuple(paragraphs), tuple(tables))
        self._container_elements[container] = result
        return result

    def _get_paragraph(self, element: etree._Element, path: str) -> Paragraph:
        paragraph = self._paragraphs_by_el.get(element)
        if paragraph is None:
            paragraph = Paragraph(element, self, path)
            self._paragraphs_by_el[element] = paragraph
            self._views_by_path[path] = paragraph
        return paragraph

    def _get_table(self, element: etree._Element, path: str) -> Table:
        table = self._tables_by_el.get(element)
        if table is None:
            cells: dict[CellRegion, Cell] = {}

            def cell_for(region: CellRegion) -> Cell:
                cell = cells.get(region)
                if cell is None:
                    cell_path = join_path(
                        path,
                        build_segment("r", region.row),
                        build_segment("c", region.col),
                    )
                    cell = Cell(
                        region.element,
                        self,
                        region.row,
                        region.col,
                        region.colspan,
                        region.rowspan,
                        cell_path,
                    )
                    cells[region] = cell
                    self._views_by_path[cell_path] = cell
                return cell

            matrix = tuple(
                tuple(cell_for(region) for region in row)
                for row in parse_table_grid(element)
            )
            table = Table(path, matrix)
            self._tables_by_el[element] = table
            self._views_by_path[path] = table
        return table

    def _blocks_for_container(
        self, container: etree._Element | None, parent_path: str
    ) -> tuple[Paragraph | Table, ...]:
        if container is None:
            return ()
        cached = self._container_blocks.get(container)
        if cached is not None:
            return cached
        scanned = self._scan_container(container)
        blocks: list[Paragraph | Table] = []
        for element, kind, index in scanned.entries:
            path = join_path(parent_path, build_segment(kind, index))
            if kind == "p":
                blocks.append(self._get_paragraph(element, path))
            else:
                blocks.append(self._get_table(element, path))
        result = tuple(blocks)
        self._container_blocks[container] = result
        return result

    def _collect_all_paragraphs(self) -> tuple[Paragraph, ...]:
        if self._all_paragraphs is not None:
            return self._all_paragraphs
        result: list[Paragraph] = []
        self._walk_paragraphs(self._blocks_for_container(self._body, ""), result)
        self._all_paragraphs = tuple(result)
        return self._all_paragraphs

    def _walk_paragraphs(
        self, blocks: tuple[Paragraph | Table, ...], out: list[Paragraph]
    ) -> None:
        for block in blocks:
            if isinstance(block, Paragraph):
                out.append(block)
            else:
                seen: set[Cell] = set()
                for row in block._matrix:
                    for cell in row:
                        if cell not in seen:
                            seen.add(cell)
                            if cell._element is not None:
                                if cell._blocks is None:
                                    cell._blocks = self._blocks_for_container(
                                        cell._element, cell._path
                                    )
                                self._walk_paragraphs(cell._blocks, out)

    def _select_block(
        self,
        container: etree._Element | None,
        kind: str,
        index: int,
        parent_path: str = "",
    ) -> Paragraph | Table:
        if container is not None:
            scanned = self._scan_container(container)
            pool = scanned.paragraphs if kind == "p" else scanned.tables
            if index < len(pool):
                element = pool[index]
                path = join_path(parent_path, build_segment(kind, index))
                return (
                    self._get_paragraph(element, path)
                    if kind == "p"
                    else self._get_table(element, path)
                )
        suffix = f" in {parent_path!r}" if parent_path else ""
        name = "paragraph" if kind == "p" else "table"
        raise LookupError(f"{name} index out of range: {kind}:{index}{suffix}")

    def _navigate(self, segments: list[tuple[str, int]]) -> Paragraph | Table | Cell:
        first_kind, first_index = segments[0]
        if first_kind not in ("p", "t"):
            raise ValueError(f"first segment must be 'p' or 't', got {first_kind!r}")
        current: Paragraph | Table | Cell = self._select_block(
            self._body, first_kind, first_index
        )
        position = 1
        num_segments = len(segments)
        while position < num_segments:
            kind, index = segments[position]
            if isinstance(current, Table):
                if kind != "r":
                    raise ValueError(f"after table expected 'r:', got {kind!r} in path")
                if position + 1 >= num_segments:
                    raise ValueError("path has 'r:' without following 'c:'")
                column_kind, column = segments[position + 1]
                if column_kind != "c":
                    raise ValueError(f"after 'r:' expected 'c:', got {column_kind!r}")
                rows, cols = current.shape
                if index >= rows or column >= cols:
                    raise LookupError(
                        f"cell out of bounds: r:{index}/c:{column} in {current._path!r}"
                    )
                current = current._matrix[index][column]
                position += 2
            elif isinstance(current, Cell):
                if kind not in ("p", "t"):
                    raise ValueError(f"after cell expected 'p:' or 't:', got {kind!r}")
                current = self._select_block(
                    current._element, kind, index, current._path
                )
                position += 1
            else:
                raise ValueError(  # noqa: TRY004
                    "paragraph has no navigable children; use '#<id>' for comments"
                )
        return current

    def _ensure_paragraph_text(self, paragraph: Paragraph) -> tuple[str, bool]:
        if paragraph._text is None or paragraph._has_runs is None:
            text, has_runs = extract_paragraph_text(paragraph._element)
            # Publish _has_runs before _text so lock-free readers observe full state.
            paragraph._has_runs = has_runs
            paragraph._text = text
        return paragraph._text, paragraph._has_runs

    def _flush_paragraph_anchors(self, element: etree._Element) -> None:
        pending = self._pending_anchors.pop(element, None)
        if pending:
            flush_comment_anchors(element, pending)

    def _flush_all_anchors(self) -> None:
        while self._pending_anchors:
            element, pending = self._pending_anchors.popitem()
            flush_comment_anchors(element, pending)

    @staticmethod
    def _comment_view(
        paragraph: Paragraph, record: CommentRecord, start: int, end: int
    ) -> Comment:
        return Comment(
            paragraph=paragraph,
            path=comment_path(paragraph._path, record.comment_id),
            start=start,
            end=end,
            text=record.text,
            author=record.author,
            date=record.date,
        )

    def _paragraph_comments(self, paragraph: Paragraph) -> tuple[Comment, ...]:
        self._flush_paragraph_anchors(paragraph._element)
        if (
            not self._may_have_source_markers
            and paragraph._element not in self._anchored_paragraphs
        ):
            return ()
        ranges, length = collect_comment_ranges(paragraph._element, paragraph._path)
        if not ranges:
            return ()
        result: list[Comment] = []
        for span in ranges:
            record = self._comments.get(span.comment_id)
            if record is None:
                continue
            start = max(0, min(span.start, length))
            end = max(start, min(span.end, length))
            result.append(self._comment_view(paragraph, record, start, end))
        return tuple(result)

    def _resolve_paragraph_comment(
        self, paragraph: Paragraph, comment_id: int
    ) -> Comment:
        self._flush_paragraph_anchors(paragraph._element)
        if (
            not self._may_have_source_markers
            and paragraph._element not in self._anchored_paragraphs
        ):
            raise LookupError(
                f"comment {comment_id} not found on paragraph {paragraph._path!r}"
            )
        ranges, length = collect_comment_ranges(paragraph._element, paragraph._path)
        for span in ranges:
            if span.comment_id == comment_id:
                record = self._comments.get(comment_id)
                if record is not None:
                    start = max(0, min(span.start, length))
                    end = max(start, min(span.end, length))
                    return self._comment_view(paragraph, record, start, end)
        raise LookupError(
            f"comment {comment_id} not found on paragraph {paragraph._path!r}"
        )
