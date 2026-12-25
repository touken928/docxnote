"""Comment creation, ranges, dates, unanchored records, and unsupported ranges."""

from dataclasses import FrozenInstanceError
from datetime import datetime, timedelta, timezone
from io import BytesIO
import zipfile

from lxml import etree
import pytest

from docxnote import Comment, DocxDocument, Paragraph, UnsupportedCommentRangeError
from tests.helpers.comments import make_docx_with_comment_markers
from tests.helpers.docx import build_docx, read_parts, reopen, write_parts
from tests.helpers.xml import NS, W, xml_part

FIXED_DATE = datetime(2020, 6, 15, 12, 30, tzinfo=timezone.utc)

RANGE_CASES = [
    pytest.param([(1, 3), (0, 2)], id="overlapping"),
    pytest.param([(0, 2), (2, 4), (4, 6)], id="adjacent"),
    pytest.param([(0, 6), (2, 4), (8, 10)], id="nested"),
    pytest.param([(0, 6), (0, 3)], id="same-start"),
    pytest.param([(0, 3), (3, 6), (6, 9)], id="sequential"),
    pytest.param([(2, 5), (1, 4), (3, 6)], id="reannotated"),
    pytest.param([(0, 10), (1, 3)], id="whole-then-partial"),
    pytest.param([(0, 3), (0, 5), (5, 10), (7, 10), (2, 8)], id="shared-boundaries"),
    pytest.param([(0, 0), (0, 4), (4, 4), (4, 10), (10, 10)], id="zero-width-mix"),
]


class TestCommentCreation:
    @pytest.mark.parametrize(
        "text,author",
        [
            ("note", "docxnote"),
            ("", "tester"),
            ("批注<>&\"'\n换行\t制表符", "测试者<>"),
            ("🎉 中文 English 日本語 한글", "作者👨‍💻"),
        ],
    )
    def test_body_author_and_frozen_view_roundtrip(self, text, author):
        document = DocxDocument.parse(build_docx(["ABCDE"]))
        paragraph = document.paragraphs[0]
        options = {} if author == "docxnote" else {"author": author}
        comment = paragraph.comment(text, 1, 3, **options)
        assert isinstance(comment, Comment)
        assert comment.paragraph is paragraph
        assert (
            comment.path,
            comment.start,
            comment.end,
            comment.text,
            comment.author,
        ) == ("p:0#0", 1, 3, text, author)
        with pytest.raises(FrozenInstanceError):
            setattr(comment, "text", "changed")
        assert isinstance(paragraph.comments, tuple)
        assert isinstance(document.comments(), tuple)

        (saved,) = reopen(document).comments()
        assert (saved.path, saved.start, saved.end, saved.text, saved.author) == (
            "p:0#0",
            1,
            3,
            text,
            author,
        )
        assert saved.paragraph.text == "ABCDE"

    @pytest.mark.parametrize(
        "start,end,expected",
        [
            pytest.param(0, None, (0, 5), id="whole-paragraph"),
            pytest.param(1, 3, (1, 3), id="partial-run"),
            pytest.param(-4, 999, (1, 5), id="negative-and-oversized"),
            pytest.param(-2, -5, (3, 3), id="reversed"),
            pytest.param(2, 2, (2, 2), id="zero-length"),
            pytest.param(0, 0, (0, 0), id="start-boundary"),
            pytest.param(99, 100, (5, 5), id="end-boundary"),
        ],
    )
    def test_slice_normalization_survives_render(self, start, end, expected):
        document = DocxDocument.parse(build_docx(["ABCDE"]))
        comment = document.paragraphs[0].comment("range", start, end)
        assert (comment.start, comment.end) == expected
        (saved,) = reopen(document).comments()
        assert (saved.start, saved.end) == expected
        assert saved.paragraph.text == "ABCDE"


class TestCommentRanges:
    @pytest.mark.parametrize("ranges", RANGE_CASES)
    @pytest.mark.parametrize(
        "mode",
        ["batched", "incremental", "reparse-between-writes"],
    )
    def test_ranges_keep_coordinates_and_start_order(self, ranges, mode):
        document = DocxDocument.parse(build_docx(["ABCDEFGHIJ"]))
        expected = []
        for index, (start, end) in enumerate(ranges):
            paragraph = document.paragraphs[0]
            added = paragraph.comment(str(index), start, end, author=f"u{index}")
            assert (added.start, added.end) == (start, end)
            expected.append((str(index), start, end, f"u{index}"))
            if mode == "batched":
                continue
            if mode == "reparse-between-writes":
                document = reopen(document)
            ordered = sorted(expected, key=lambda row: row[1])
            for current in (document, reopen(document)):
                paragraph = current.paragraphs[0]
                assert paragraph.text == "ABCDEFGHIJ"
                assert [
                    (c.text, c.start, c.end, c.author) for c in paragraph.comments
                ] == ordered
                assert [
                    (c.text, c.start, c.end, c.author) for c in current.comments()
                ] == ordered

        if mode == "batched":
            ordered = sorted(expected, key=lambda row: row[1])
            rendered = document.render()
            for current in (
                document,
                DocxDocument.parse(rendered, keep_comments=True),
            ):
                paragraph = current.paragraphs[0]
                assert paragraph.text == "ABCDEFGHIJ"
                assert [
                    (c.text, c.start, c.end, c.author) for c in paragraph.comments
                ] == ordered
                assert [
                    (c.text, c.start, c.end, c.author) for c in current.comments()
                ] == ordered

    def test_equal_start_markers_preserve_document_order(self):
        data = make_docx_with_comment_markers(
            ["text"],
            {
                0: [
                    ("commentRangeStart", 0),
                    ("commentRangeStart", 1),
                    ("commentRangeEnd", 0),
                    ("commentRangeStart", 2),
                    ("commentRangeEnd", 2),
                    ("commentRangeEnd", 1),
                ]
            },
            comment_meta={i: (str(i), "author", None) for i in range(3)},
        )
        document = DocxDocument.parse(data, keep_comments=True)
        for current in (document, reopen(document)):
            expected = ["p:0#0", "p:0#1", "p:0#2"]
            assert [c.path for c in current.paragraphs[0].comments] == expected
            assert [c.path for c in current.comments()] == expected


class TestCommentDates:
    @pytest.mark.parametrize(
        "raw,expected",
        [
            (None, None),
            ("", None),
            ("   ", None),
            ("not-a-date", None),
            ("2024-01-01T00:00:00Z", datetime(2024, 1, 1, tzinfo=timezone.utc)),
        ],
    )
    def test_source_date_view_and_verbatim_preservation(self, raw, expected):
        data = make_docx_with_comment_markers(
            ["AAA"],
            {0: [("commentRangeStart", 0), ("commentRangeEnd", 0)]},
            comment_meta={0: ("body", "orig", raw)},
        )
        document = DocxDocument.parse(data, keep_comments=True)
        assert [c.date for c in document.comments()] == [expected]
        output = document.render()
        assert xml_part(output, "word/comments.xml")[0].get(W + "date") == raw
        assert [
            c.date for c in DocxDocument.parse(output, keep_comments=True).comments()
        ] == [expected]

    @pytest.mark.parametrize(
        "date",
        [
            None,
            datetime(2020, 6, 15, 12, 30, tzinfo=timezone.utc),
            datetime(2020, 6, 15, 20, 30, tzinfo=timezone(timedelta(hours=8))),
        ],
    )
    def test_new_date_is_aware_and_serialized_in_utc(self, date):
        document = DocxDocument.parse(build_docx(["ABCDE"]))
        before = datetime.now().astimezone()
        created = document.paragraphs[0].comment("dated", date=date)
        after = datetime.now().astimezone()
        assert created.date is not None and created.date.tzinfo is not None
        if date is None:
            assert before <= created.date <= after
        else:
            assert created.date == date
        output = document.render()
        expected = created.date.astimezone(timezone.utc).replace(microsecond=0)
        assert xml_part(output, "word/comments.xml")[0].get(
            W + "date"
        ) == expected.strftime("%Y-%m-%dT%H:%M:%SZ")
        assert (
            DocxDocument.parse(output, keep_comments=True).comments()[0].date
            == expected
        )


class TestUnanchoredComments:
    def test_unanchored_records_survive_reparse_and_reserve_ids(self):
        document = DocxDocument.parse(build_docx(["ABCDE"]))
        assert document.add_comment("unanchored", "record author", date=FIXED_DATE) == 0
        assert document.comments() == ()
        with pytest.raises(LookupError):
            document.resolve("p:0#0")

        paragraph = document.resolve("p:0")
        assert isinstance(paragraph, Paragraph)
        assert paragraph.comment("anchored", 1, 4, date=FIXED_DATE).path == "p:0#1"
        rendered = document.render()
        with zipfile.ZipFile(BytesIO(rendered)) as archive:
            root = etree.fromstring(archive.read("word/comments.xml"))
            assert [element.get(W + "id") for element in root] == ["0", "1"]
            first = root[0]
            assert first.get(W + "author") == "record author"
            assert first.get(W + "date") == "2020-06-15T12:30:00Z"
            text = first.find("./w:p/w:r/w:t", NS)
            assert text is not None and text.text == "unanchored"

        reopened = DocxDocument.parse(rendered, keep_comments=True)
        assert [(c.path, c.start, c.end) for c in reopened.comments()] == [
            ("p:0#1", 1, 4)
        ]
        assert reopened.add_comment("another unanchored", date=FIXED_DATE) == 2
        p0 = reopened.resolve("p:0")
        assert isinstance(p0, Paragraph)
        assert p0.comment("next anchor", date=FIXED_DATE).path == "p:0#3"
        assert {c.path for c in reopen(reopened).comments()} == {"p:0#1", "p:0#3"}

    def test_stripping_unanchored_records_resets_ids_and_removes_part(self):
        document = DocxDocument.parse(build_docx(["ABCDE"]))
        document.add_comment("unanchored", date=FIXED_DATE)
        stripped = reopen(document, keep_comments=False)
        assert stripped.comments() == ()
        with zipfile.ZipFile(BytesIO(stripped.render())) as archive:
            assert "word/comments.xml" not in archive.namelist()
        assert (
            stripped.paragraphs[0].comment("replacement", date=FIXED_DATE).path
            == "p:0#0"
        )

    def test_rejected_empty_paragraph_does_not_allocate_an_id(self):
        document = DocxDocument.parse(build_docx(["", "ABCDE"]))
        with pytest.raises(ValueError, match="no text runs"):
            document.paragraphs[0].comment("rejected")
        assert (
            document.paragraphs[1].comment("accepted", date=FIXED_DATE).path == "p:1#0"
        )


class TestUnsupportedAndDuplicateSourceComments:
    @pytest.mark.parametrize(
        "markers,affected",
        [
            pytest.param(
                {0: [("commentRangeStart", 0)], 1: [("commentRangeEnd", 0)]},
                [0, 1],
                id="cross-paragraph",
            ),
            pytest.param({0: [("commentRangeStart", 0)]}, [0], id="unclosed"),
        ],
    )
    def test_unsupported_ranges_preserve_xml_reject_views_and_can_be_stripped(
        self, markers, affected
    ):
        data = make_docx_with_comment_markers(
            ["AAA", "BBB"], markers, comment_meta={0: ("body", "orig", None)}
        )
        document = DocxDocument.parse(data, keep_comments=True)
        assert issubclass(UnsupportedCommentRangeError, ValueError)
        assert etree.tostring(
            xml_part(document.render()), method="c14n"
        ) == etree.tostring(xml_part(data), method="c14n")
        paragraphs = document.paragraphs
        assert len(paragraphs) == 2
        for index in affected:
            with pytest.raises(UnsupportedCommentRangeError):
                _ = paragraphs[index].comments
            with pytest.raises(UnsupportedCommentRangeError):
                document.resolve(f"p:{index}#0")
        with pytest.raises(UnsupportedCommentRangeError):
            document.comments()

        stripped = DocxDocument.parse(data)
        assert stripped.comments() == ()
        assert all(p.comments == () for p in stripped.paragraphs)

    def test_closed_source_range_has_zero_width_at_its_markers(self):
        data = make_docx_with_comment_markers(
            ["AAA"],
            {0: [("commentRangeStart", 0), ("commentRangeEnd", 0)]},
            comment_meta={0: ("closed", "orig", None)},
        )
        (comment,) = DocxDocument.parse(data, keep_comments=True).comments()
        assert (comment.text, comment.start, comment.end) == ("closed", 0, 0)

    def test_duplicate_source_comment_ids_keep_last_wins_semantics(self):
        data = make_docx_with_comment_markers(
            ["AAA"],
            {0: [("commentRangeStart", 0), ("commentRangeEnd", 0)]},
            comment_meta={0: ("first", "a1", None)},
        )
        parts = read_parts(data)
        root = etree.fromstring(parts["word/comments.xml"])
        dup = etree.SubElement(root, W + "comment", {W + "id": "0", W + "author": "a2"})
        p = etree.SubElement(dup, W + "p")
        r = etree.SubElement(p, W + "r")
        etree.SubElement(r, W + "t").text = "second"
        parts["word/comments.xml"] = etree.tostring(root)

        doc = DocxDocument.parse(write_parts(parts), keep_comments=True)
        (comment,) = doc.comments()
        assert (comment.text, comment.author) == ("second", "a2")
        (saved,) = reopen(doc).comments()
        assert (saved.text, saved.author) == ("second", "a2")
