"""DOCX ZIP parts and relationships, preserving compression for untouched entries."""

import io
import posixpath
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


class DocxPackage:
    """Keep source parts intact and replace only parts owned by the comment engine."""

    __slots__ = ("_archive", "comments_part")

    def __init__(self, data: bytes) -> None:
        self._archive = zipfile.ZipFile(io.BytesIO(data))
        self.comments_part = "word/comments.xml"

    def read(self, path: str) -> bytes:
        return self._archive.read(path)

    def find_comments_part(self) -> str:
        """Resolve the comments relationship relative to the document part."""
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

        output = io.BytesIO()
        with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as target:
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
                target.writestr(copy_info, self.read(name))
            for name, content in replacements.items():
                if content is not None:
                    target.writestr(name, content)
        return output.getvalue()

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
