"""OOXML namespace constants and inline/block XML mutation helpers for tests."""

import zipfile
from io import BytesIO

from docx.text.paragraph import Paragraph as PythonDocxParagraph
from docx.text.run import Run as PythonDocxRun
from lxml import etree

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
W = "{" + NS["w"] + "}"
R = "{" + NS["r"] + "}"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

HYPERLINK_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
)


def xml_part(data: bytes, name: str = "word/document.xml") -> etree._Element:
    """Parse an XML part directly from DOCX bytes."""
    with zipfile.ZipFile(BytesIO(data)) as archive:
        return etree.fromstring(archive.read(name))


def add_hyperlink(
    paragraph: PythonDocxParagraph,
    text: str,
    url: str = "https://example.com",
) -> etree._Element:
    """Append an external w:hyperlink run to a python-docx paragraph."""
    rel_id = paragraph.part.relate_to(url, HYPERLINK_REL_TYPE, is_external=True)
    hyperlink = etree.Element(W + "hyperlink", {R + "id": rel_id})
    run = etree.SubElement(hyperlink, W + "r")
    etree.SubElement(run, W + "t").text = text
    paragraph._p.append(hyperlink)
    return hyperlink


def wrap_in_sdt(element: etree._Element) -> etree._Element:
    """Wrap an existing XML element in a transparent w:sdt/w:sdtContent control."""
    parent = element.getparent()
    assert parent is not None
    index = parent.index(element)
    sdt = etree.Element(W + "sdt")
    etree.SubElement(sdt, W + "sdtPr")
    content = etree.SubElement(sdt, W + "sdtContent")
    content.append(element)
    parent.insert(index, sdt)
    return sdt


def add_textbox(
    run: PythonDocxRun | etree._Element, text: str, *, kind: str = "drawing"
) -> etree._Element:
    """Embed a w:pict or w:drawing textbox paragraph inside a run."""
    run_el = run if isinstance(run, etree._Element) else run._r
    container = etree.SubElement(run_el, W + kind)
    if kind == "pict":
        shape = etree.SubElement(container, "{urn:schemas-microsoft-com:vml}shape")
        box = etree.SubElement(shape, "{urn:schemas-microsoft-com:vml}textbox")
    else:
        box = etree.SubElement(
            container,
            "{http://schemas.microsoft.com/office/word/2010/wordprocessingShape}txbx",
        )
    content = etree.SubElement(box, W + "txbxContent")
    inner = etree.SubElement(content, W + "p")
    inner_run = etree.SubElement(inner, W + "r")
    etree.SubElement(inner_run, W + "t").text = text
    return container
