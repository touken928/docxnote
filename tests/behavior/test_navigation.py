"""Document traversal, canonical view identity, path resolution, and content controls."""

import pytest
from docx import Document

from docxnote import Cell, Comment, DocxDocument, Paragraph, Table
from tests.helpers.docx import reopen, save_docx
from tests.helpers.xml import wrap_in_sdt


@pytest.fixture
def sample_doc():
    source = Document()
    source.add_paragraph("first")
    table = source.add_table(rows=1, cols=2)
    table.cell(0, 0).text = "left"
    table.cell(0, 1).text = "right"
    source.add_paragraph("")
    source.add_table(rows=2, cols=1)
    source.add_paragraph("last")
    return DocxDocument.parse(save_docx(source))


class TestNavigationAndResolution:
    def test_blocks_and_paragraphs_preserve_order_and_cache_tuples(self, sample_doc):
        blocks = sample_doc.blocks
        assert isinstance(blocks, tuple)
        assert sample_doc.blocks is blocks
        assert [(type(block), block.path) for block in blocks] == [
            (Paragraph, "p:0"),
            (Table, "t:0"),
            (Paragraph, "p:1"),
            (Table, "t:1"),
            (Paragraph, "p:2"),
        ]
        assert [p.text for p in blocks if isinstance(p, Paragraph)] == [
            "first",
            "",
            "last",
        ]
        assert [t.shape for t in blocks if isinstance(t, Table)] == [(1, 2), (2, 1)]

        paragraphs = sample_doc.paragraphs
        assert isinstance(paragraphs, tuple)
        assert sample_doc.paragraphs is paragraphs
        assert [(p.path, p.text) for p in paragraphs] == [
            ("p:0", "first"),
            ("t:0/r:0/c:0/p:0", "left"),
            ("t:0/r:0/c:1/p:0", "right"),
            ("p:1", ""),
            ("t:1/r:0/c:0/p:0", ""),
            ("t:1/r:1/c:0/p:0", ""),
            ("p:2", "last"),
        ]

    @pytest.mark.parametrize(
        "path,kind",
        [
            ("p:2", Paragraph),
            ("t:0", Table),
            ("t:0/r:0/c:1", Cell),
            ("t:0/r:0/c:1/p:0", Paragraph),
        ],
    )
    def test_resolve_returns_canonical_singleton(self, sample_doc, path, kind):
        first = sample_doc.resolve(path)
        second = sample_doc.resolve(path)
        assert isinstance(first, kind)
        assert first.path == path
        assert first is second

    @pytest.mark.parametrize(
        "path,error",
        [
            ("", ValueError),
            ("  p:0  ", ValueError),
            ("p:0/", ValueError),
            ("p:0 / #0", ValueError),
            ("p:999", LookupError),
            ("t:999", LookupError),
            ("t:0/p:0", ValueError),
            ("t:0/r:0", ValueError),
            ("t:0/r:0/p:0", ValueError),
            ("t:0/r:9/c:0", LookupError),
            ("t:0/r:0/c:0/p:999", LookupError),
            ("t:0/r:0/c:0/t:999", LookupError),
            ("p:0#999", LookupError),
            ("t:0#0", ValueError),
            ("p:0/p:0", ValueError),
            ("r:0/c:0", ValueError),
        ],
    )
    def test_resolve_distinguishes_invalid_syntax_from_missing_objects(
        self, sample_doc, path, error
    ):
        with pytest.raises(error):
            sample_doc.resolve(path)

    def test_comments_are_collected_in_document_order_and_roundtrip(self, sample_doc):
        # Write in reverse document order; reads must still follow document order.
        for path in ("p:2", "t:0/r:0/c:1/p:0", "p:0"):
            paragraph = sample_doc.resolve(path)
            assert isinstance(paragraph, Paragraph)
            paragraph.comment(path, 0, 2)
        expected_paths = ["p:0#2", "t:0/r:0/c:1/p:0#1", "p:2#0"]
        for current in (sample_doc, reopen(sample_doc)):
            assert [c.path for c in current.comments()] == expected_paths
            for path in expected_paths:
                comment = current.resolve(path)
                assert isinstance(comment, Comment)
                assert (comment.path, comment.start, comment.end) == (path, 0, 2)
                assert comment.text == comment.paragraph.path
                assert comment.paragraph is current.resolve(comment.paragraph.path)


class TestContentControls:
    @pytest.mark.parametrize("in_cell", [False, True])
    def test_nested_content_controls_are_transparent(self, in_cell):
        source = Document()
        container = source.add_table(rows=1, cols=1).cell(0, 0) if in_cell else source
        if in_cell:
            empty = container.paragraphs[0]._p
            parent = empty.getparent()
            assert parent is not None
            parent.remove(empty)
        wrap_in_sdt(wrap_in_sdt(container.add_paragraph("inside")._p))
        table = container.add_table(rows=1, cols=1)
        table.cell(0, 0).text = "nested table"
        wrap_in_sdt(table._tbl)
        # Cells add a mandatory empty paragraph after a nested table.
        if in_cell:
            empty = container.paragraphs[-1]._p
            parent = empty.getparent()
            assert parent is not None
            parent.remove(empty)
        container.add_paragraph("outside")

        doc = DocxDocument.parse(save_docx(source))
        prefix = "t:0/r:0/c:0/" if in_cell else ""
        expected = [
            (prefix + "p:0", "inside"),
            (prefix + "t:0/r:0/c:0/p:0", "nested table"),
            (prefix + "p:1", "outside"),
        ]
        assert [(p.path, p.text) for p in doc.paragraphs] == expected
        for path, text in expected:
            paragraph = doc.resolve(path)
            assert isinstance(paragraph, Paragraph)
            assert paragraph.text == text

        paragraph = doc.resolve(prefix + "p:0")
        assert isinstance(paragraph, Paragraph)
        paragraph.comment("control note", 1, 4)
        assert [(c.path, c.start, c.end) for c in reopen(doc).comments()] == [
            (prefix + "p:0#0", 1, 4)
        ]
