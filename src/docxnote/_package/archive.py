"""DOCX ZIP parts and relationships, with streaming copy and compression preservation."""

from __future__ import annotations

import io
import os
import posixpath
import shutil
import tempfile
from typing import IO
import zipfile

from lxml import etree

from .._xml.tags import XML_PARSER

COMMENTS_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
)
RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
COMMENTS_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
)
DOCUMENT_PART = "word/document.xml"
DOCUMENT_RELS_PART = "word/_rels/document.xml.rels"
CONTENT_TYPES_PART = "[Content_Types].xml"

# Entries larger than this threshold are streamed in chunks rather than buffered in RAM.
_STREAM_CHUNK_SIZE = 256 * 1024

# Media and archive formats that are already compressed; avoid wasting CPU re-deflating.
_PRECOMPRESSED_SUFFIXES = (
    ".jpg",
    ".jpeg",
    ".png",
    ".gif",
    ".webp",
    ".mp4",
    ".m4a",
    ".mp3",
    ".zip",
    ".woff2",
)


def _as_str_path(value: str | os.PathLike[str] | IO[bytes]) -> str | None:
    if isinstance(value, str):
        return value
    if isinstance(value, os.PathLike):
        raw = value.__fspath__()
        if isinstance(raw, str):
            return raw
        raise TypeError("bytes paths are not supported; pass a str or Path")
    return None


class DocxPackage:
    """Keep source parts intact and replace only parts owned by the comment engine."""

    __slots__ = (
        "_archive",
        "_source_path",
        "_source_stream",
        "_closed",
        "comments_part",
    )

    def __init__(self, data: bytes) -> None:
        self._archive = zipfile.ZipFile(io.BytesIO(data), "r")
        self._source_path: str | None = None
        self._source_stream: IO[bytes] | None = None
        self._closed = False
        self.comments_part = "word/comments.xml"

    @classmethod
    def from_source(cls, source: str | os.PathLike[str] | IO[bytes]) -> DocxPackage:
        """Open a DOCX archive from a file path or seekable binary stream."""
        if isinstance(source, (bytes, bytearray, memoryview)):
            raise TypeError(
                "open() expects a file path or binary stream; use DocxDocument.parse() for bytes"
            )
        package = cls.__new__(cls)
        package._closed = False
        package.comments_part = "word/comments.xml"
        path = _as_str_path(source)
        if path is not None:
            package._archive = zipfile.ZipFile(path, "r")
            package._source_path = path
            package._source_stream = None
        else:
            assert not isinstance(source, (str, os.PathLike))
            package._archive = zipfile.ZipFile(source, "r")
            package._source_path = None
            package._source_stream = source
        return package

    def close(self) -> None:
        """Close the archive (does not close caller-supplied stream objects)."""
        if not self._closed:
            self._closed = True
            self._archive.close()

    def _ensure_open(self) -> None:
        if self._closed:
            raise ValueError("Document archive is closed")

    def read(self, path: str) -> bytes:
        self._ensure_open()
        return self._archive.read(path)

    def find_comments_part(self) -> str:
        """Resolve the comments relationship relative to the document part."""
        self._ensure_open()
        try:
            root = etree.fromstring(self.read(DOCUMENT_RELS_PART), parser=XML_PARSER)
        except KeyError:
            return "word/comments.xml"
        for relationship in root:
            if relationship.get("Type") == COMMENTS_REL_TYPE:
                target = relationship.get("Target")
                if not target or relationship.get("TargetMode") == "External":
                    raise ValueError("comments relationship must target a package part")
                part = posixpath.normpath(posixpath.join("/word", target)).lstrip("/")
                if not part:
                    raise ValueError("comments relationship must target a package part")
                return part
        return "word/comments.xml"

    def render(
        self,
        document_xml: bytes,
        comments_xml: bytes | None,
        *,
        keep_comments: bool,
    ) -> bytes:
        self._ensure_open()
        replacements = self._build_replacements(
            document_xml, comments_xml, keep_comments=keep_comments
        )
        output = io.BytesIO()
        self._write_zip(output, replacements)
        return output.getvalue()

    def save(
        self,
        target: str | os.PathLike[str] | IO[bytes],
        document_xml: bytes,
        comments_xml: bytes | None,
        *,
        keep_comments: bool,
    ) -> None:
        """Stream the updated archive to a file path or writable binary stream."""
        self._ensure_open()
        if isinstance(target, (bytes, bytearray, memoryview)):
            raise TypeError(
                "save() expects a file path or writable binary stream; use doc.render() for bytes"
            )
        replacements = self._build_replacements(
            document_xml, comments_xml, keep_comments=keep_comments
        )
        target_path = _as_str_path(target)
        if target_path is not None:
            if self._is_same_file(target_path):
                self._save_in_place(target_path, replacements)
            else:
                with open(target_path, "wb") as output_file:
                    self._write_zip(output_file, replacements)
        else:
            assert not isinstance(target, (str, os.PathLike))
            if self._source_stream is not None and target is self._source_stream:
                buffer = io.BytesIO()
                self._write_zip(buffer, replacements)
                self._archive.close()
                target.seek(0)
                target.truncate(0)
                target.write(buffer.getvalue())
                target.seek(0)
                self._archive = zipfile.ZipFile(target, "r")
            else:
                self._write_zip(target, replacements)

    def _is_same_file(self, target_path: str) -> bool:
        if self._source_path is None:
            return False
        try:
            return os.path.samefile(self._source_path, target_path)
        except OSError:
            return os.path.abspath(self._source_path) == os.path.abspath(target_path)

    def _save_in_place(
        self, target_path: str, replacements: dict[str, bytes | None]
    ) -> None:
        parent_dir = os.path.dirname(os.path.abspath(target_path))
        fd, temp_path = tempfile.mkstemp(
            dir=parent_dir, prefix=".docxnote-", suffix=".tmp"
        )
        try:
            with os.fdopen(fd, "wb") as temp_file:
                self._write_zip(temp_file, replacements)
            self._archive.close()
            os.replace(temp_path, target_path)
            self._archive = zipfile.ZipFile(target_path, "r")
            self._source_path = target_path
        except Exception:
            try:
                os.unlink(temp_path)
            except OSError:
                pass
            if self._archive.fp is None and not self._closed:
                # Restore archive handle if replacement failed after closing.
                self._archive = zipfile.ZipFile(self._source_path or target_path, "r")
            raise

    def _build_replacements(
        self,
        document_xml: bytes,
        comments_xml: bytes | None,
        *,
        keep_comments: bool,
    ) -> dict[str, bytes | None]:
        include_comments = comments_xml is not None
        replacements: dict[str, bytes | None] = {
            DOCUMENT_PART: document_xml,
            self.comments_part: comments_xml,
            CONTENT_TYPES_PART: self._content_types(include_comments),
        }
        relationships = self._document_relationships(include_comments)
        if relationships is not None:
            replacements[DOCUMENT_RELS_PART] = relationships
        if not keep_comments or not include_comments:
            replacements[self._comments_relationships_part()] = None
        return replacements

    def _write_zip(
        self, target_stream: IO[bytes], replacements: dict[str, bytes | None]
    ) -> None:
        with zipfile.ZipFile(target_stream, "w", zipfile.ZIP_DEFLATED) as target:
            for info in self._archive.infolist():
                name = info.filename
                if name in replacements:
                    continue
                copy_info = zipfile.ZipInfo(name, date_time=info.date_time)
                copy_info.external_attr = info.external_attr
                if info.compress_type == zipfile.ZIP_STORED or name.lower().endswith(
                    _PRECOMPRESSED_SUFFIXES
                ):
                    copy_info.compress_type = zipfile.ZIP_STORED
                else:
                    copy_info.compress_type = info.compress_type
                if info.file_size <= _STREAM_CHUNK_SIZE:
                    target.writestr(copy_info, self._archive.read(info))
                else:
                    with (
                        self._archive.open(info, "r") as src,
                        target.open(
                            copy_info,
                            "w",
                            force_zip64=info.file_size >= zipfile.ZIP64_LIMIT,
                        ) as dst,
                    ):
                        shutil.copyfileobj(src, dst, _STREAM_CHUNK_SIZE)
            for name, content in replacements.items():
                if content is not None:
                    target.writestr(name, content)

    def _comments_relationships_part(self) -> str:
        return posixpath.join(
            posixpath.dirname(self.comments_part),
            "_rels",
            posixpath.basename(self.comments_part) + ".rels",
        )

    def _document_relationships(self, include_comments: bool) -> bytes | None:
        try:
            root = etree.fromstring(self.read(DOCUMENT_RELS_PART), parser=XML_PARSER)
        except KeyError:
            if not include_comments:
                return None
            root = etree.Element(f"{{{RELS_NS}}}Relationships", nsmap={None: RELS_NS})
        namespace = etree.QName(root).namespace or RELS_NS
        has_comments = False
        for relationship in list(root):
            if relationship.get("Type") == COMMENTS_REL_TYPE:
                if include_comments:
                    has_comments = True
                else:
                    root.remove(relationship)
        if include_comments and not has_comments:
            etree.SubElement(
                root,
                f"{{{namespace}}}Relationship",
                attrib={
                    "Id": self._next_relationship_id(root),
                    "Type": COMMENTS_REL_TYPE,
                    "Target": posixpath.relpath(self.comments_part, "word"),
                },
            )
        return etree.tostring(root, xml_declaration=True, encoding="UTF-8")

    @staticmethod
    def _next_relationship_id(root: etree._Element) -> str:
        ids = (
            int(rid[3:])
            for rel in root
            if (rid := rel.get("Id", "")).startswith("rId")
            and rid[3:].isascii()
            and rid[3:].isdigit()
        )
        return f"rId{max(ids, default=0) + 1}"

    def _content_types(self, include_comments: bool) -> bytes:
        root = etree.fromstring(self.read(CONTENT_TYPES_PART), parser=XML_PARSER)
        namespace = etree.QName(root).namespace or CONTENT_TYPES_NS
        part_name = "/" + self.comments_part
        for override in list(root):
            if override.get("PartName") == part_name:
                root.remove(override)
        if include_comments:
            etree.SubElement(
                root,
                f"{{{namespace}}}Override",
                attrib={
                    "PartName": part_name,
                    "ContentType": COMMENTS_CONTENT_TYPE,
                },
            )
        return etree.tostring(root, xml_declaration=True, encoding="UTF-8")
