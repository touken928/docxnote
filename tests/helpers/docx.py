"""DOCX generation, ZIP inspection/patching, and roundtrip helpers for tests."""

import zipfile
from io import BytesIO

from docx import Document
from docx.document import Document as WordDocument

from docxnote import DocxDocument


def save_docx(document: WordDocument) -> bytes:
    """Serialize a python-docx Document to bytes."""
    buffer = BytesIO()
    document.save(buffer)
    return buffer.getvalue()


def build_docx(paragraph_texts: list[str]) -> bytes:
    """Create a simple DOCX containing one paragraph per string."""
    document = Document()
    for text in paragraph_texts:
        document.add_paragraph(text)
    return save_docx(document)


def read_parts(data: bytes) -> dict[str, bytes]:
    """Read all ZIP entries, asserting there are no duplicate filenames."""
    with zipfile.ZipFile(BytesIO(data)) as archive:
        names = archive.namelist()
        assert len(names) == len(set(names)), "duplicate ZIP entries"
        return {name: archive.read(name) for name in names}


def write_parts(parts: dict[str, bytes]) -> bytes:
    """Build a deflated ZIP archive from a filename -> bytes mapping."""
    buffer = BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in parts.items():
            archive.writestr(name, data)
    return buffer.getvalue()


def with_media_entry(
    docx_bytes: bytes,
    arcname: str,
    payload: bytes,
    *,
    compress_type: int = zipfile.ZIP_STORED,
) -> bytes:
    """Return a copy of a DOCX archive with an added media entry."""
    output = BytesIO()
    with (
        zipfile.ZipFile(BytesIO(docx_bytes), "r") as zin,
        zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for info in zin.infolist():
            zout.writestr(info, zin.read(info.filename))
        zout.writestr(
            zipfile.ZipInfo(arcname),
            payload,
            compress_type=compress_type,
        )
    return output.getvalue()


def reopen(document: DocxDocument, *, keep_comments: bool = True) -> DocxDocument:
    """Render and reparse a DocxDocument in one step."""
    return DocxDocument.parse(document.render(), keep_comments=keep_comments)
