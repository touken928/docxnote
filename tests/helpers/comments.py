"""Source comment and relocated-part builders independent of docxnote internals."""

import posixpath

from lxml import etree

from docxnote import DocxDocument, Paragraph

from .docx import build_docx, read_parts, write_parts
from .xml import HYPERLINK_REL_TYPE, NS, R, W

COMMENTS_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
)
COMMENTS_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
)


def make_docx_with_comment_markers(
    paragraph_texts: list[str],
    markers: dict[int, list[tuple[str, int]]],
    *,
    comment_meta: dict[int, tuple[str, str, str | None]] | None = None,
) -> bytes:
    """Build DOCX bytes with raw commentRangeStart/End markers and comments.xml."""
    parts = read_parts(build_docx(paragraph_texts))
    root = etree.fromstring(parts["word/document.xml"])
    paragraphs = root.findall("./w:body/w:p", NS)
    for index, entries in markers.items():
        paragraph = paragraphs[index]
        offset = int(len(paragraph) > 0 and paragraph[0].tag == W + "pPr")
        for position, (tag, comment_id) in enumerate(entries, offset):
            paragraph.insert(
                position, etree.Element(W + tag, {W + "id": str(comment_id)})
            )
    parts["word/document.xml"] = etree.tostring(root)

    comments = etree.Element(W + "comments", nsmap=NS)
    for comment_id, (text, author, date) in (comment_meta or {}).items():
        comment = etree.SubElement(
            comments, W + "comment", {W + "id": str(comment_id), W + "author": author}
        )
        if date is not None:
            comment.set(W + "date", date)
        paragraph = etree.SubElement(comment, W + "p")
        run = etree.SubElement(paragraph, W + "r")
        etree.SubElement(run, W + "t").text = text
    parts["word/comments.xml"] = etree.tostring(comments)

    rels = etree.fromstring(parts["word/_rels/document.xml.rels"])
    etree.SubElement(
        rels,
        "Relationship",
        {"Id": "testComments", "Type": COMMENTS_REL_TYPE, "Target": "comments.xml"},
    )
    parts["word/_rels/document.xml.rels"] = etree.tostring(rels)
    types = etree.fromstring(parts["[Content_Types].xml"])
    etree.SubElement(
        types,
        f"{{{types.nsmap[None]}}}Override",
        {"PartName": "/word/comments.xml", "ContentType": COMMENTS_CONTENT_TYPE},
    )
    parts["[Content_Types].xml"] = etree.tostring(types)
    return write_parts(parts)


def make_relocated_comments_docx(
    target: str, part: str
) -> tuple[bytes, str, bytes, dict[str, str]]:
    """Build a DOCX whose comments part lives at a custom target with its own .rels."""
    doc = DocxDocument.parse(build_docx(["ABCDE"]))
    paragraph = doc.resolve("p:0")
    assert isinstance(paragraph, Paragraph)
    paragraph.comment("original", 0, 3)

    parts = read_parts(doc.render())
    comments = etree.fromstring(parts.pop("word/comments.xml"))
    comment_para = comments.find("./w:comment/w:p", NS)
    assert comment_para is not None
    hyperlink = etree.SubElement(comment_para, W + "hyperlink", {R + "id": "rId1"})
    hyperlink.append(comment_para[0])
    parts[part] = etree.tostring(comments)

    rels = etree.fromstring(parts["word/_rels/document.xml.rels"])
    comment_rel = next(r for r in rels if r.get("Type") == COMMENTS_REL_TYPE)
    comment_rel.set("Target", target)
    original_rel = dict(comment_rel.attrib)
    parts["word/_rels/document.xml.rels"] = etree.tostring(rels)

    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(
        b"/word/comments.xml", ("/" + part).encode()
    )
    rels_part = posixpath.join(
        posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels"
    )
    parts[rels_part] = (
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Type="'
        + HYPERLINK_REL_TYPE.encode()
        + b'" Target="https://example.com" TargetMode="External"/></Relationships>'
    )
    return write_parts(parts), rels_part, parts[rels_part], original_rel
