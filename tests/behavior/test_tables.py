"""Table grids, merged cells, omitted grid lanes, cell content, and nested tables."""

from docx import Document
from lxml import etree
import pytest

from docxnote import Cell, DocxDocument, Paragraph, Table
from tests.helpers.docx import read_parts, reopen, save_docx, write_parts
from tests.helpers.xml import W, xml_part


def _cell_text(cell: Cell) -> str:
    return "\n".join(
        block.text for block in cell.blocks if isinstance(block, Paragraph)
    )


def _rewrite_table(data: bytes, row_specs: list[tuple[int, int]], mutate=None) -> bytes:
    parts = read_parts(data)
    root = etree.fromstring(parts["word/document.xml"])
    table = root.find(f".//{W}tbl")
    assert table is not None
    for row, (before, after) in zip(table.findall(f"./{W}tr"), row_specs, strict=True):
        properties = row.find(f"./{W}trPr")
        if properties is None:
            properties = etree.Element(W + "trPr")
            row.insert(0, properties)
        for tag, value in (("gridBefore", before), ("gridAfter", after)):
            if value:
                etree.SubElement(properties, W + tag).set(W + "val", str(value))
    if mutate is not None:
        mutate(table)
    parts["word/document.xml"] = etree.tostring(root)
    return write_parts(parts)


def _document_with_grid_lanes(*, before=0, after=0, grid_width=5, rows=2) -> bytes:
    document = Document()
    table = document.add_table(rows=rows, cols=3)
    for row_index, row in enumerate(table.rows):
        for cell_index, cell in enumerate(row.cells):
            cell.text = f"R{row_index}C{cell_index}"
    parts = read_parts(save_docx(document))
    root = etree.fromstring(parts["word/document.xml"])
    grid = root.find(f".//{W}tbl/{W}tblGrid")
    assert grid is not None
    grid.clear()
    for _ in range(grid_width):
        etree.SubElement(grid, W + "gridCol")
    parts["word/document.xml"] = etree.tostring(root)
    return _rewrite_table(write_parts(parts), [(before, after)] * rows)


class TestTableGridAndMerges:
    @pytest.mark.parametrize(
        "rows,cols", [(1, 1), (2, 2), (3, 4), (5, 3), (1, 5), (10, 1)]
    )
    def test_rectangular_grid_shape_bounds_paths_and_content(self, rows, cols):
        source = Document()
        original = source.add_table(rows=rows, cols=cols)
        for row in range(rows):
            for col in range(cols):
                original.cell(row, col).text = f"R{row}C{col}"
        document = DocxDocument.parse(save_docx(source))
        table = document.resolve("t:0")
        assert isinstance(table, Table)
        assert table.shape == (rows, cols)
        for row in range(rows):
            for col in range(cols):
                cell = table[row, col]
                assert cell.bounds == (row, col, row + 1, col + 1)
                assert cell.path == f"t:0/r:{row}/c:{col}"
                blocks = cell.blocks
                assert isinstance(blocks, tuple) and len(blocks) == 1
                assert isinstance(blocks[0], Paragraph)
                assert blocks[0].text == original.cell(row, col).text
        for index in [(-1, 0), (0, -1), (rows, 0), (0, cols)]:
            with pytest.raises(IndexError, match="out of bounds"):
                _ = table[index]

    def test_mixed_merges_share_origin_bounds_and_traversal(self):
        source = Document()
        original = source.add_table(rows=5, cols=5)
        for row in range(5):
            for col in range(5):
                original.cell(row, col).text = f"R{row}C{col}"
        regions = [(0, 0, 1, 3), (1, 4, 4, 5), (2, 1, 4, 3)]
        for index, (top, left, bottom, right) in enumerate(regions):
            original.cell(top, left).merge(
                original.cell(bottom - 1, right - 1)
            ).text = f"MERGED{index}"
        document = DocxDocument.parse(save_docx(source))
        table = document.resolve("t:0")
        assert isinstance(table, Table)
        assert table.shape == (5, 5)
        for row in range(5):
            for col in range(5):
                bounds = next(
                    (
                        region
                        for region in regions
                        if region[0] <= row < region[2]
                        and region[1] <= col < region[3]
                    ),
                    (row, col, row + 1, col + 1),
                )
                origin = table[bounds[0], bounds[1]]
                cell = table[row, col]
                assert cell is origin
                assert cell.bounds == bounds
                assert cell.path == f"t:0/r:{bounds[0]}/c:{bounds[1]}"
                assert [p.text for p in cell.blocks if isinstance(p, Paragraph)] == [
                    original.cell(row, col).text
                ]
                assert document.resolve(f"t:0/r:{row}/c:{col}") is cell
        paths = [p.path for p in document.paragraphs]
        assert len(paths) == len(set(paths)) == 18

    def test_table_without_tblgrid_and_invalid_grid_span_falls_back_safely(self):
        source = Document()
        table = source.add_table(rows=1, cols=2)
        table.cell(0, 0).text = "A"
        table.cell(0, 1).text = "B"
        parts = read_parts(save_docx(source))
        root = etree.fromstring(parts["word/document.xml"])
        tbl = root.find(f".//{W}tbl")
        assert tbl is not None
        grid = tbl.find(f"./{W}tblGrid")
        assert grid is not None
        tbl.remove(grid)
        tc_pr = tbl.find(f"./{W}tr/{W}tc/{W}tcPr")
        assert tc_pr is not None
        etree.SubElement(tc_pr, W + "gridSpan").set(W + "val", "invalid")
        parts["word/document.xml"] = etree.tostring(root)

        parsed = DocxDocument.parse(write_parts(parts))
        view = parsed.resolve("t:0")
        assert isinstance(view, Table)
        assert view.shape == (1, 2)
        assert (_cell_text(view[0, 0]), _cell_text(view[0, 1])) == ("A", "B")


class TestGridLanes:
    def test_standard_vertical_merge_preserves_following_cells(self):
        document = Document()
        table = document.add_table(rows=2, cols=3)
        for row_index, row in enumerate(table.rows):
            for cell_index, cell in enumerate(row.cells):
                cell.text = f"R{row_index}C{cell_index}"
        table.cell(0, 0).merge(table.cell(1, 0)).text = "MERGED"

        parsed = DocxDocument.parse(save_docx(document))
        view = next(block for block in parsed.blocks if isinstance(block, Table))
        assert view.shape == (2, 3)
        assert _cell_text(view[0, 0]) == "MERGED"
        assert view[0, 0] is view[1, 0]
        assert view[0, 0].bounds == (0, 0, 2, 1)
        assert [_cell_text(view[0, 1]), _cell_text(view[0, 2])] == ["R0C1", "R0C2"]
        assert [_cell_text(view[1, 1]), _cell_text(view[1, 2])] == ["R1C1", "R1C2"]
        assert view[0, 1].bounds == (0, 1, 1, 2)
        assert view[1, 1].bounds == (1, 1, 2, 2)
        assert view[1, 2].bounds == (1, 2, 2, 3)

    def test_grid_before_and_after_expose_synthetic_empty_cells(self):
        doc_before = DocxDocument.parse(
            _document_with_grid_lanes(before=1, grid_width=4)
        )
        t_before = next(b for b in doc_before.blocks if isinstance(b, Table))
        assert t_before.shape == (2, 4)
        assert t_before[0, 0].blocks == ()
        assert t_before[0, 0].bounds == (0, 0, 1, 1)
        assert t_before[0, 0].path == "t:0/r:0/c:0"
        assert doc_before.resolve("t:0/r:0/c:0") is t_before[0, 0]
        assert _cell_text(t_before[0, 1]) == "R0C0"

        doc_after = DocxDocument.parse(_document_with_grid_lanes(after=1, grid_width=4))
        t_after = next(b for b in doc_after.blocks if isinstance(b, Table))
        assert t_after.shape == (2, 4)
        assert _cell_text(t_after[0, 2]) == "R0C2"
        assert t_after[0, 3].blocks == ()
        assert t_after[0, 3].bounds == (0, 3, 1, 4)
        assert doc_after.resolve("t:0/r:0/c:3") is t_after[0, 3]

        doc_both = DocxDocument.parse(
            _document_with_grid_lanes(before=1, after=1, grid_width=5)
        )
        t_both = next(b for b in doc_both.blocks if isinstance(b, Table))
        assert t_both.shape == (2, 5)
        assert _cell_text(t_both[0, 0]) == ""
        assert _cell_text(t_both[0, 1]) == "R0C0"
        assert _cell_text(t_both[1, 3]) == "R1C2"
        assert _cell_text(t_both[1, 4]) == ""

    def test_uneven_rows_keep_logical_coordinates(self):
        data = _document_with_grid_lanes(grid_width=5)

        def remove_last_cell(tbl):
            row0 = tbl.findall(f"./{W}tr")[0]
            row0.remove(row0.findall(f"./{W}tc")[-1])

        document = DocxDocument.parse(
            _rewrite_table(data, [(1, 2), (0, 2)], remove_last_cell)
        )
        table = next(block for block in document.blocks if isinstance(block, Table))
        assert table.shape == (2, 5)
        assert _cell_text(table[0, 0]) == ""
        assert _cell_text(table[0, 1]) == "R0C0"
        assert _cell_text(table[0, 2]) == "R0C1"
        assert _cell_text(table[0, 3]) == ""
        assert _cell_text(table[1, 2]) == "R1C2"
        assert _cell_text(table[1, 4]) == ""
        assert table[0, 3].bounds == (0, 3, 1, 4)
        assert document.resolve(table[0, 3].path) is table[0, 3]

    def test_spans_and_vertical_merges_follow_leading_offset(self):
        data = _document_with_grid_lanes(before=1, after=1, grid_width=6)
        xml = xml_part(data)
        rows = xml.findall(f".//{W}tbl/{W}tr")

        first_pr = rows[0].findall(f"./{W}tc")[0].find(f"./{W}tcPr")
        assert first_pr is not None
        etree.SubElement(first_pr, W + "gridSpan").set(W + "val", "2")
        etree.SubElement(first_pr, W + "vMerge").set(W + "val", "restart")
        cont_pr = rows[1].findall(f"./{W}tc")[0].find(f"./{W}tcPr")
        assert cont_pr is not None
        etree.SubElement(cont_pr, W + "gridSpan").set(W + "val", "2")
        etree.SubElement(cont_pr, W + "vMerge")

        files = read_parts(data)
        files["word/document.xml"] = etree.tostring(xml)
        document = DocxDocument.parse(write_parts(files))
        table = next(block for block in document.blocks if isinstance(block, Table))
        merged = table[0, 1]
        assert table.shape == (2, 6)
        assert table[0, 1] is table[0, 2] is table[1, 1] is table[1, 2]
        assert _cell_text(merged) == "R0C0"
        assert merged.bounds == (0, 1, 2, 3)
        assert merged.path == "t:0/r:0/c:1"
        assert document.resolve(merged.path) is merged
        assert _cell_text(table[0, 0]) == ""

    def test_vertical_merge_terminates_on_shifted_boundary_or_omitted_lane(self):
        data = _document_with_grid_lanes(grid_width=4, rows=3)

        def add_shifted_merge(tbl):
            rows = tbl.findall(f"./{W}tr")
            first = rows[0].findall(f"./{W}tc")[0].find(f"./{W}tcPr")
            etree.SubElement(first, W + "vMerge").set(W + "val", "restart")
            cont = rows[1].findall(f"./{W}tc")[1].find(f"./{W}tcPr")
            etree.SubElement(cont, W + "vMerge")

        doc_shifted = DocxDocument.parse(
            _rewrite_table(data, [(1, 0), (0, 1), (1, 0)], add_shifted_merge)
        )
        t1 = next(b for b in doc_shifted.blocks if isinstance(b, Table))
        assert t1[0, 1] is t1[1, 1]
        assert t1[2, 1] is not t1[0, 1]
        assert t1[0, 1].bounds == (0, 1, 2, 2)
        assert t1[2, 1].bounds == (2, 1, 3, 2)

        def add_omitted_merge(tbl):
            rows = tbl.findall(f"./{W}tr")
            first = rows[0].findall(f"./{W}tc")[0].find(f"./{W}tcPr")
            etree.SubElement(first, W + "vMerge").set(W + "val", "restart")
            cont = rows[1].findall(f"./{W}tc")[0].find(f"./{W}tcPr")
            etree.SubElement(cont, W + "vMerge")

        doc_omitted = DocxDocument.parse(
            _rewrite_table(data, [(1, 0), (2, 0), (0, 1)], add_omitted_merge)
        )
        t2 = next(b for b in doc_omitted.blocks if isinstance(b, Table))
        assert t2[0, 1].bounds == (0, 1, 1, 2)
        assert t2[1, 1] is not t2[0, 1]
        assert t2[1, 1].path == "t:0/r:1/c:1"
        assert t2[2, 1].path == "t:0/r:2/c:1"


class TestCellContentAndNestedTables:
    @pytest.mark.parametrize(
        "texts",
        [
            [""],
            ["one"],
            ["first", "second", "third"],
            ["<>&\"'", "中文 🎉", "line\nbreak\ttab"],
        ],
    )
    def test_cell_paragraphs_and_comments_roundtrip(self, texts):
        source = Document()
        cell = source.add_table(rows=1, cols=1).cell(0, 0)
        for index, text in enumerate(texts):
            paragraph = cell.paragraphs[0] if index == 0 else cell.add_paragraph()
            paragraph.add_run(text).bold = True
        document = DocxDocument.parse(save_docx(source))
        table = document.resolve("t:0")
        assert isinstance(table, Table)
        blocks = table[0, 0].blocks
        assert isinstance(blocks, tuple)
        assert all(isinstance(block, Paragraph) for block in blocks)
        assert [p.text for p in blocks if isinstance(p, Paragraph)] == texts
        if texts[0]:
            document.paragraphs[0].comment("cell note", 0, 1)
            (saved,) = reopen(document).comments()
            assert (saved.path, saved.start, saved.end) == ("t:0/r:0/c:0/p:0#0", 0, 1)
        else:
            paragraph = document.paragraphs[0]
            assert (paragraph.text, paragraph.path) == ("", "t:0/r:0/c:0/p:0")

    def test_nested_tables_keep_local_shapes_order_and_paths(self):
        source = Document()
        outer = source.add_table(rows=2, cols=2)
        outer.cell(0, 0).text = "plain outer"
        cell = outer.cell(0, 1)
        cell.text = "before"
        inner = cell.add_table(rows=2, cols=2)
        for row in range(2):
            for col in range(2):
                inner.cell(row, col).text = f"inner {row},{col}"
        cell.paragraphs[-1].text = "after"
        deep = inner.cell(1, 0).add_table(rows=1, cols=1)
        deep.cell(0, 0).text = "deep"

        document = DocxDocument.parse(save_docx(source))
        table = document.resolve("t:0")
        assert isinstance(table, Table) and table.shape == (2, 2)
        assert _cell_text(table[0, 0]) == "plain outer"

        blocks = table[0, 1].blocks
        assert [type(block) for block in blocks] == [Paragraph, Table, Paragraph]
        assert [b.text for b in blocks if isinstance(b, Paragraph)] == [
            "before",
            "after",
        ]
        nested = blocks[1]
        assert isinstance(nested, Table) and nested.shape == (2, 2)
        assert _cell_text(nested[0, 1]) == "inner 0,1"

        deep_path = "t:0/r:0/c:1/t:0/r:1/c:0/t:0/r:0/c:0/p:0"
        paragraph = document.resolve(deep_path)
        assert isinstance(paragraph, Paragraph) and paragraph.text == "deep"
        paragraph.comment("nested note", 1, 3)

        reopened = reopen(document)
        (saved,) = reopened.comments()
        assert (saved.path, saved.start, saved.end) == (deep_path + "#0", 1, 3)
        assert [(p.path, p.text) for p in reopened.paragraphs] == [
            (p.path, p.text) for p in document.paragraphs
        ]
