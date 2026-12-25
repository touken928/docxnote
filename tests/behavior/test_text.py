"""Host-paragraph text extraction, whitespace preservation, inline wrappers, and text boxes."""

from io import BytesIO

from docx import Document
from lxml import etree
import pytest

from docxnote import Comment, DocxDocument, Paragraph
from tests.helpers.docx import build_docx, reopen, save_docx
from tests.helpers.xml import NS, W, XML_SPACE, add_hyperlink, add_textbox, xml_part


class TestPlainTextAndWhitespace:
    @pytest.mark.parametrize(
        "runs",
        [
            pytest.param(["普通 ", "粗体", " ", "斜体"], id="formatting"),
            pytest.param(["第一行", "\n", "第二行"], id="break"),
            pytest.param(["列1", "\t", "列2"], id="tab"),
            pytest.param(["<>&\"' 中文 🎉"], id="unicode-and-escaping"),
            pytest.param([""], id="empty"),
            pytest.param(["  前导", "    多个空格", "尾随  "], id="whitespace"),
        ],
    )
    def test_text_matches_python_docx_before_and_after_render(self, runs):
        source = Document()
        paragraph = source.add_paragraph()
        for text in runs:
            run = paragraph.add_run(text)
            run.bold = True
            run.italic = True
        data = save_docx(source)
        expected = [p.text for p in Document(BytesIO(data)).paragraphs]
        assert expected == ["".join(runs)]
        document = DocxDocument.parse(data)
        assert [p.text for p in document.paragraphs] == expected
        assert [p.text for p in reopen(document, keep_comments=False).paragraphs] == (
            expected
        )

    @pytest.mark.parametrize(
        "text,start,end,fragments",
        [
            pytest.param("AB CD", 2, 4, ["AB", " C", "D"], id="leading"),
            pytest.param("AB CD", 0, 3, ["AB ", "CD"], id="trailing"),
            pytest.param("A B", 1, 2, ["A", " ", "B"], id="whitespace-only"),
        ],
    )
    def test_split_whitespace_preserves_xml_space(self, text, start, end, fragments):
        document = DocxDocument.parse(build_docx([text]))
        document.paragraphs[0].comment("mark", start, end)
        output = document.render()
        nodes = xml_part(output).findall(".//w:t", NS)
        assert [node.text for node in nodes] == fragments
        for node in nodes:
            if node.text and node.text != node.text.strip():
                assert node.get(XML_SPACE) == "preserve"
        (saved,) = DocxDocument.parse(output, keep_comments=True).comments()
        assert (saved.start, saved.end, saved.paragraph.text) == (start, end, text)


class TestInlineContainers:
    @pytest.mark.parametrize(
        "prefix,text,start,end,expected",
        [
            ("", "ClickHere", 0, 5, (0, 5)),
            ("AB", "CDEF", -4, 999, (2, 6)),
        ],
    )
    def test_hyperlink_partial_range(self, prefix, text, start, end, expected):
        source = Document()
        paragraph = source.add_paragraph(prefix)
        add_hyperlink(paragraph, text)
        document = DocxDocument.parse(save_docx(source))
        paragraph_view = document.paragraphs[0]
        assert paragraph_view.text == prefix + text
        created = paragraph_view.comment("link", start, end)
        assert (created.start, created.end) == expected
        output = document.render()
        (saved,) = DocxDocument.parse(output, keep_comments=True).comments()
        assert (saved.start, saved.end) == expected
        assert saved.paragraph.text == prefix + text
        assert xml_part(output).find(".//w:hyperlink", NS) is not None

    def test_partial_comment_preserves_symbol_attributes(self):
        source = Document()
        run = source.add_paragraph().add_run("ABCD")
        symbol = etree.Element(W + "sym", {W + "font": "Wingdings", W + "char": "F04A"})
        run._r.append(symbol)
        document = DocxDocument.parse(save_docx(source))
        document.paragraphs[0].comment("inner", 1, 3)
        output = document.render()
        symbols = xml_part(output).findall(".//w:sym", NS)
        assert len(symbols) == 1
        assert dict(symbols[0].attrib) == dict(symbol.attrib)
        (saved,) = DocxDocument.parse(output, keep_comments=True).comments()
        assert (saved.start, saved.end, saved.paragraph.text) == (1, 3, "ABCD")

    @pytest.mark.parametrize(
        "start,end,expected_slice",
        [
            (0, 7, "before "),
            (7, 11, "link"),
            (11, 17, " after"),
        ],
    )
    def test_comment_adjacent_to_hyperlink_keeps_markers_outside_wrapper(
        self, start, end, expected_slice
    ):
        source = Document()
        paragraph = source.add_paragraph("before ")
        add_hyperlink(paragraph, "link")
        paragraph.add_run(" after")

        document = DocxDocument.parse(save_docx(source))
        paragraph_view = document.paragraphs[0]
        assert paragraph_view.text[start:end] == expected_slice
        paragraph_view.comment("boundary", start, end)

        output = document.render()
        saved_hyperlink = xml_part(output).find(".//w:hyperlink", NS)
        assert saved_hyperlink is not None
        for tag in ("commentRangeStart", "commentRangeEnd", "commentReference"):
            assert saved_hyperlink.findall(f".//w:{tag}", NS) == []
        (saved,) = DocxDocument.parse(output, keep_comments=True).comments()
        assert (saved.start, saved.end) == (start, end)


class TestTextboxAndSharedCoordinates:
    @pytest.mark.parametrize("kind", ["pict", "drawing"])
    def test_textbox_is_preserved_but_excluded_from_host_coordinates(self, kind):
        source = Document()
        run = source.add_paragraph().add_run("AB")
        add_textbox(run, "BOX", kind=kind)
        etree.SubElement(run._r, W + "t").text = "YZ"

        doc = DocxDocument.parse(save_docx(source))
        paragraph = doc.resolve("p:0")
        assert isinstance(paragraph, Paragraph)
        assert paragraph.text == "ABYZ"
        comment = paragraph.comment("after box", 2, 3)
        resolved = doc.resolve(comment.path)
        assert isinstance(resolved, Comment)
        assert (resolved.start, resolved.end) == (2, 3)

        rendered = doc.render()
        reopened = DocxDocument.parse(rendered, keep_comments=True)
        reopened_paragraph = reopened.resolve("p:0")
        assert isinstance(reopened_paragraph, Paragraph)
        assert reopened_paragraph.text == "ABYZ"
        assert [(c.start, c.end) for c in reopened.comments()] == [(2, 3)]

        root = xml_part(rendered)
        boxes = root.findall(".//w:txbxContent", NS)
        assert len(boxes) == 1
        text = boxes[0].find(".//w:t", NS)
        assert text is not None and text.text == "BOX"
        assert not boxes[0].findall(".//w:commentRangeStart", NS)

    def test_repeated_splits_preserve_coordinates_formatting_and_drawings(self):
        source = Document()
        paragraph = source.add_paragraph()
        paragraph.add_run("A")
        control = etree.Element(W + "sdt")
        paragraph._p.append(control)
        content = etree.SubElement(control, W + "sdtContent")
        hyperlink = etree.SubElement(content, W + "hyperlink", {W + "anchor": "bm"})
        run = etree.SubElement(hyperlink, W + "r")
        properties = etree.SubElement(run, W + "rPr")
        etree.SubElement(properties, W + "b")
        etree.SubElement(run, W + "t").text = "B "
        etree.SubElement(run, W + "tab")
        etree.SubElement(run, W + "t").text = "中🙂"
        etree.SubElement(run, W + "br")
        add_textbox(run, "EXCLUDED", kind="drawing")
        etree.SubElement(run, W + "t").text = "CD"
        paragraph.add_run("Z")

        document = DocxDocument.parse(save_docx(source))
        first = document.resolve("p:0")
        second = document.resolve("p:0")
        assert isinstance(first, Paragraph) and first is second
        expected_text = "AB \t中🙂\nCDZ"
        assert first.text == expected_text

        expected_ranges = {}
        for index, (start, end) in enumerate(((2, 8), (4, 6), (7, 8), (3, 3), (0, 10))):
            added = first.comment(f"range {index}", start, end)
            expected_ranges[added.path] = (start, end)
            assert first.text == expected_text
            assert {
                c.path: (c.start, c.end) for c in first.comments
            } == expected_ranges

        rendered = document.render()
        reopened = DocxDocument.parse(rendered, keep_comments=True)
        assert reopened.paragraphs[0].text == expected_text
        assert {
            c.path: (c.start, c.end) for c in reopened.comments()
        } == expected_ranges

        root = xml_part(rendered)
        assert len(root.findall(".//w:drawing", NS)) == 1
        box_text = root.find(".//w:txbxContent/w:p/w:r/w:t", NS)
        assert box_text is not None and box_text.text == "EXCLUDED"
        for run_el in root.findall(".//w:hyperlink/w:r", NS):
            if run_el.find("./w:t", NS) is not None:
                assert run_el.find("./w:rPr/w:b", NS) is not None
