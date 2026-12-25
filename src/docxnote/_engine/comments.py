"""Comment bodies and live XML storage with cached rendering."""

from copy import deepcopy
from dataclasses import dataclass
from datetime import datetime, timezone

from lxml import etree

from .._xml.tags import (
    COMMENTS_NSMAP,
    W_AUTHOR,
    W_COMMENT,
    W_COMMENTS,
    W_DATE,
    W_ID,
    W_INITIALS,
    W_P,
    W_R,
    W_T,
    W_TAB,
    XML_PARSER,
)
from .._xml.text import run_text, set_text


@dataclass(frozen=True, slots=True)
class CommentRecord:
    comment_id: int
    text: str
    author: str
    date: datetime | None
    source_element: etree._Element | None = None


class CommentStore:
    """Own comment IDs, metadata, and live comments.xml root under the engine lock.

    Existing comment elements stay directly in ``_root`` so rendering avoids
    deep-copying preserved comments and caches serialized bytes until mutation.
    """

    __slots__ = (
        "_records",
        "_by_id",
        "_root",
        "_flushed_count",
        "_rendered_cache",
        "_next_id",
    )

    def __init__(self) -> None:
        self._records: list[CommentRecord] = []
        self._by_id: dict[int, CommentRecord] = {}
        self._root: etree._Element | None = None
        self._flushed_count = 0
        self._rendered_cache: bytes | None = None
        self._next_id = 0

    @classmethod
    def parse(cls, data: bytes) -> "CommentStore":
        store = cls()
        root = etree.fromstring(data, parser=XML_PARSER)
        store._root = root
        seen_ids: set[int] = set()
        has_duplicates = False
        for element in list(root):
            raw_id = element.get(W_ID)
            if not raw_id:
                root.remove(element)
                continue
            try:
                comment_id = int(raw_id)
            except ValueError:
                root.remove(element)
                continue
            if comment_id in seen_ids:
                has_duplicates = True
            seen_ids.add(comment_id)
            store._append(
                CommentRecord(
                    comment_id,
                    _comment_text(element),
                    element.get(W_AUTHOR, "") or "",
                    _parse_date(element.get(W_DATE)),
                    element,
                )
            )
            if comment_id >= store._next_id:
                store._next_id = comment_id + 1
        if has_duplicates:
            # Preserve original record order while applying last-wins semantics for duplicate IDs.
            rebuilt = [
                deepcopy(current.source_element)
                for record in store._records
                if (current := store._by_id[record.comment_id]).source_element
                is not None
            ]
            root[:] = rebuilt
        store._flushed_count = len(store._records)
        return store

    def create(
        self, text: str, author: str, date: datetime | None = None
    ) -> CommentRecord:
        record = CommentRecord(
            self._next_id,
            text,
            author,
            date if date is not None else datetime.now().astimezone(),
        )
        self._append(record)
        self._next_id += 1
        self._rendered_cache = None
        return record

    def _append(self, record: CommentRecord) -> None:
        self._records.append(record)
        self._by_id[record.comment_id] = record

    def get(self, comment_id: int) -> CommentRecord | None:
        return self._by_id.get(comment_id)

    def render(self) -> bytes | None:
        if not self._records:
            return None
        if self._rendered_cache is not None:
            return self._rendered_cache
        if self._root is None:
            self._root = etree.Element(W_COMMENTS, nsmap=COMMENTS_NSMAP)
        if self._flushed_count < len(self._records):
            for record in self._records[self._flushed_count :]:
                self._root.append(_new_comment_element(record))
            self._flushed_count = len(self._records)
        self._rendered_cache = etree.tostring(
            self._root, xml_declaration=True, encoding="UTF-8", standalone=True
        )
        return self._rendered_cache


def _comment_text(element: etree._Element) -> str:
    # Comment bodies retain descendant-paragraph extraction.
    return "\n".join(
        "".join(run_text(run) for run in paragraph.iter(W_R))
        for paragraph in element.iter(W_P)
    )


def _parse_date(value: str | None) -> datetime | None:
    """Interpret w:date without changing the preserved source attribute."""
    if not value:
        return None
    stripped = value.strip()
    if not stripped:
        return None
    try:
        return datetime.fromisoformat(stripped)
    except ValueError:
        return None


def _format_date(value: datetime) -> str:
    if value.tzinfo is None:
        value = value.replace(tzinfo=timezone.utc)
    return value.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _new_comment_element(record: CommentRecord) -> etree._Element:
    assert record.date is not None
    element = etree.Element(
        W_COMMENT,
        attrib={
            W_ID: str(record.comment_id),
            W_AUTHOR: record.author,
            W_DATE: _format_date(record.date),
            W_INITIALS: record.author[0].upper() if record.author else "D",
        },
    )
    for line in record.text.split("\n"):
        paragraph = etree.SubElement(element, W_P)
        run = etree.SubElement(paragraph, W_R)
        for index, segment in enumerate(line.split("\t")):
            if index:
                etree.SubElement(run, W_TAB)
            if segment or "\t" not in line:
                set_text(etree.SubElement(run, W_T), segment)
    return element
