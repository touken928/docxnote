"""Package serialization, XML preservation, custom part paths, and streaming file I/O."""

from io import BytesIO
from pathlib import Path
import zipfile

from lxml import etree
import pytest

from docxnote import DocxDocument, Paragraph
from tests.helpers.comments import (
    COMMENTS_CONTENT_TYPE,
    COMMENTS_REL_TYPE,
    make_docx_with_comment_markers,
    make_relocated_comments_docx,
)
from tests.helpers.docx import (
    build_docx,
    read_parts,
    reopen,
    with_media_entry,
    write_parts,
)
from tests.helpers.xml import NS, W, xml_part


def _large_media_docx(text: str = "Hello streaming world") -> tuple[bytes, bytes]:
    # >256 KiB payload to exercise chunked streaming copy.
    payload = b"\xff\xd8\xff\xe0" + (bytes(range(256)) * 2048)
    return with_media_entry(
        build_docx([text]),
        "word/media/large.jpg",
        payload,
        compress_type=zipfile.ZIP_STORED,
    ), payload


class TestRoundtripAndPreservation:
    @pytest.mark.parametrize("count", [0, 1, 3])
    def test_new_comments_have_matching_parts_relationships_and_anchors(self, count):
        data = build_docx(["ABCDEFGHIJ"])
        document = DocxDocument.parse(data)
        paragraph = document.paragraphs[0]
        for index in range(count):
            paragraph.comment(
                f"note {index}", index, index + 1, author=f"author {index}"
            )
        output = document.render()
        parts = read_parts(output)
        assert read_parts(document.render()) == parts
        changed = {
            "word/document.xml",
            "word/comments.xml",
            "word/_rels/document.xml.rels",
            "[Content_Types].xml",
        }
        for name, original in read_parts(data).items():
            if name not in changed:
                assert parts[name] == original

        root = xml_part(output)
        assert root.tag == W + "document"
        rels = [
            r
            for r in etree.fromstring(parts["word/_rels/document.xml.rels"])
            if r.get("Type") == COMMENTS_REL_TYPE
        ]
        overrides = [
            r
            for r in etree.fromstring(parts["[Content_Types].xml"])
            if r.get("PartName") == "/word/comments.xml"
        ]
        assert len(rels) == len(overrides) == int(count > 0)
        expected_ids = [str(index) for index in range(count)]
        for tag in ("commentRangeStart", "commentRangeEnd", "commentReference"):
            assert (
                sorted(
                    el.get(W + "id") or "" for el in root.findall(f".//w:{tag}", NS)
                )
                == expected_ids
            )
        if count:
            assert (
                rels[0].tag
                == "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"
            )
            assert rels[0].get("Target") == "comments.xml"
            assert (
                overrides[0].tag
                == "{http://schemas.openxmlformats.org/package/2006/content-types}Override"
            )
            assert overrides[0].get("ContentType") == COMMENTS_CONTENT_TYPE
            comments = etree.fromstring(parts["word/comments.xml"])
            assert comments.tag == W + "comments"
            assert [c.get(W + "id") for c in comments] == expected_ids
            assert [c.get(W + "author") for c in comments] == [
                f"author {index}" for index in range(count)
            ]
        else:
            assert "word/comments.xml" not in parts

        assert [
            (c.text, c.start, c.end)
            for c in DocxDocument.parse(output, keep_comments=True).comments()
        ] == [(f"note {index}", index, index + 1) for index in range(count)]

    @pytest.mark.parametrize("keep", [False, True], ids=["strip", "preserve"])
    def test_existing_comments_follow_preservation_policy(self, keep):
        data = make_docx_with_comment_markers(
            ["ABCDE"],
            {0: [("commentRangeStart", 7), ("commentRangeEnd", 7)]},
            comment_meta={7: ("original", "orig", None)},
        )
        document = DocxDocument.parse(data, keep_comments=keep)
        expected = ["original"] if keep else []
        assert [c.text for c in document.comments()] == expected
        assert [c.text for c in document.paragraphs[0].comments] == expected
        output = document.render()
        if not keep:
            parts = read_parts(output)
            assert "word/comments.xml" not in parts
            assert not any(
                r.get("Type") == COMMENTS_REL_TYPE
                for r in xml_part(output, "word/_rels/document.xml.rels")
            )
            assert not any(
                r.get("PartName") == "/word/comments.xml"
                for r in xml_part(output, "[Content_Types].xml")
            )
            for tag in ("commentRangeStart", "commentRangeEnd", "commentReference"):
                assert xml_part(output).findall(f".//w:{tag}", NS) == []
        assert [
            c.text for c in DocxDocument.parse(output, keep_comments=True).comments()
        ] == expected
        created = document.paragraphs[0].comment("new")
        assert created.path == ("p:0#8" if keep else "p:0#0")

    @pytest.mark.parametrize(
        "append", [False, True], ids=["render-only", "append-comment"]
    )
    def test_source_comment_xml_is_preserved_verbatim(self, append):
        data = make_docx_with_comment_markers(
            ["Hello world"],
            {0: [("commentRangeStart", 0), ("commentRangeEnd", 0)]},
            comment_meta={0: ("第一段批注", "orig", "2024-01-01T00:00:00Z")},
        )
        parts = read_parts(data)
        root = etree.fromstring(parts["word/comments.xml"])
        root.set("{urn:test}source", "retained")
        comment = root[0]
        comment.set(W + "initials", "ZZ")
        comment.set("{http://schemas.microsoft.com/office/word/2012/wordml}done", "1")
        run = comment.find("./w:p/w:r", NS)
        assert run is not None
        props = etree.Element(W + "rPr")
        etree.SubElement(props, W + "b")
        run.insert(0, props)
        paragraph = etree.SubElement(comment, W + "p")
        run = etree.SubElement(paragraph, W + "r")
        etree.SubElement(run, W + "t").text = "第二段批注"
        etree.SubElement(run, W + "tab")
        etree.SubElement(run, W + "t").text = "tab"
        etree.SubElement(run, W + "br")
        etree.SubElement(run, W + "t").text = "break"
        parts["word/comments.xml"] = etree.tostring(root)
        expected_xml = etree.tostring(comment, method="c14n")
        expected_text = "第一段批注\n第二段批注\ttab\nbreak"

        document = DocxDocument.parse(write_parts(parts), keep_comments=True)
        assert document.comments()[0].text == expected_text
        if append:
            assert document.paragraphs[0].comment("new", 0, 5).path == "p:0#1"
        output = document.render()
        result = xml_part(output, "word/comments.xml")
        assert dict(result.attrib) == dict(root.attrib)
        assert len(result) == 1 + append
        assert etree.tostring(result[0], method="c14n") == expected_xml
        assert [
            c.text for c in DocxDocument.parse(output, keep_comments=True).comments()
        ] == ([expected_text, "new"] if append else [expected_text])

    def test_untouched_media_preserves_zip_stored_across_renders(self):
        payload = b"\xff\xd8\xff\xe0" + bytes(range(256)) * 64
        source = with_media_entry(
            build_docx(["Hello world"]),
            "word/media/image1.jpg",
            payload,
            compress_type=zipfile.ZIP_STORED,
        )
        document = DocxDocument.parse(source)
        document.paragraphs[0].comment("check image", 0, 5)
        for rendered in (document.render(), document.render()):
            with zipfile.ZipFile(BytesIO(rendered), "r") as archive:
                info = archive.getinfo("word/media/image1.jpg")
                assert info.compress_type == zipfile.ZIP_STORED
                assert archive.read("word/media/image1.jpg") == payload


class TestCustomCommentPartPaths:
    @pytest.mark.parametrize(
        "target,part",
        [
            ("notes.xml", "word/notes.xml"),
            ("notes/../notes/comments1.xml", "word/notes/comments1.xml"),
            ("/custom/comments1.xml", "custom/comments1.xml"),
        ],
    )
    def test_keep_relocated_comments_and_append_without_collisions(self, target, part):
        data, rels_part, rels_data, original_rel = make_relocated_comments_docx(
            target, part
        )
        doc = DocxDocument.parse(data, keep_comments=True)
        assert [(c.path, c.text) for c in doc.comments()] == [("p:0#0", "original")]
        paragraph = doc.resolve("p:0")
        assert isinstance(paragraph, Paragraph)
        assert paragraph.comment("new", 3, 5).path == "p:0#1"

        rendered = doc.render()
        with zipfile.ZipFile(BytesIO(rendered)) as archive:
            assert archive.namelist().count(part) == 1
            assert "word/comments.xml" not in archive.namelist()
            assert archive.read(rels_part) == rels_data
            comments = etree.fromstring(archive.read(part))
            hyperlink = comments.find("./w:comment/w:p/w:hyperlink", NS)
            assert hyperlink is not None
            assert hyperlink.get(f"{{{NS['r']}}}id") == "rId1"
            types = etree.fromstring(archive.read("[Content_Types].xml"))
            assert sum(r.get("PartName") == "/" + part for r in types) == 1
            rels = etree.fromstring(archive.read("word/_rels/document.xml.rels"))
            assert [
                dict(r.attrib) for r in rels if r.get("Type") == COMMENTS_REL_TYPE
            ] == [original_rel]

        assert [(c.text, c.start, c.end) for c in reopen(doc).comments()] == [
            ("original", 0, 3),
            ("new", 3, 5),
        ]

    @pytest.mark.parametrize("append", [False, True])
    def test_strip_relocated_comments_removes_old_part_relationships(self, append):
        part = "word/notes/comments1.xml"
        data, rels_part, _, _ = make_relocated_comments_docx("notes/comments1.xml", part)
        doc = DocxDocument.parse(data)
        if append:
            doc.paragraphs[0].comment("replacement")
        rendered = doc.render()
        with zipfile.ZipFile(BytesIO(rendered)) as archive:
            assert rels_part not in archive.namelist()
            if not append:
                assert part not in archive.namelist()
                types = etree.fromstring(archive.read("[Content_Types].xml"))
                assert not any(r.get("PartName") == "/" + part for r in types)
        assert [
            c.text for c in DocxDocument.parse(rendered, keep_comments=True).comments()
        ] == (["replacement"] if append else [])

    def test_external_comments_relationship_is_rejected(self):
        parts = read_parts(build_docx(["Hello"]))
        rels = etree.fromstring(parts["word/_rels/document.xml.rels"])
        etree.SubElement(
            rels,
            "Relationship",
            {
                "Id": "rIdExt",
                "Type": COMMENTS_REL_TYPE,
                "Target": "https://example.com/comments.xml",
                "TargetMode": "External",
            },
        )
        parts["word/_rels/document.xml.rels"] = etree.tostring(rels)
        with pytest.raises(ValueError, match="package part"):
            DocxDocument.parse(write_parts(parts))


class TestStreamingIO:
    def test_open_and_save_different_path_streams_large_media(self, tmp_path: Path):
        raw, media_payload = _large_media_docx()
        src = tmp_path / "input.docx"
        dst = tmp_path / "output.docx"
        src.write_bytes(raw)

        with DocxDocument.open(src) as doc:
            doc.paragraphs[0].comment("review", 0, 5, author="alice")
            doc.save(dst)

        with zipfile.ZipFile(dst, "r") as archive:
            assert archive.testzip() is None
            info = archive.getinfo("word/media/large.jpg")
            assert info.compress_type == zipfile.ZIP_STORED
            assert archive.read("word/media/large.jpg") == media_payload

        with DocxDocument.open(str(dst), keep_comments=True) as reopened:
            (comment,) = reopened.comments()
            assert (comment.text, comment.start, comment.end, comment.author) == (
                "review",
                0,
                5,
                "alice",
            )

    def test_save_in_place_replaces_atomically_and_reopens_handle(self, tmp_path: Path):
        raw, media_payload = _large_media_docx("ABCDEFGH")
        path = tmp_path / "in_place.docx"
        path.write_bytes(raw)

        with DocxDocument.open(path, keep_comments=True) as doc:
            doc.paragraphs[0].comment("first", 0, 3)
            doc.save(path)
            doc.paragraphs[0].comment("second", 4, 8)
            doc.save(path)
            rendered = doc.render()

        assert [p.name for p in tmp_path.iterdir()] == ["in_place.docx"]
        for source in (path.read_bytes(), rendered):
            with zipfile.ZipFile(BytesIO(source), "r") as archive:
                assert archive.read("word/media/large.jpg") == media_payload
            reopened = DocxDocument.parse(source, keep_comments=True)
            assert [(c.text, c.start, c.end) for c in reopened.comments()] == [
                ("first", 0, 3),
                ("second", 4, 8),
            ]

    def test_open_and_save_binary_streams_preserve_caller_ownership(self):
        raw, media_payload = _large_media_docx("Stream test")
        input_stream = BytesIO(raw)
        output_stream = BytesIO()

        with DocxDocument.open(input_stream) as doc:
            doc.paragraphs[0].comment("streamed", 0, 6)
            doc.save(output_stream)

        assert not input_stream.closed
        assert not output_stream.closed

        output_stream.seek(0)
        with DocxDocument.open(output_stream, keep_comments=True) as reopened:
            (comment,) = reopened.comments()
            assert (comment.text, comment.start, comment.end) == ("streamed", 0, 6)
        with zipfile.ZipFile(output_stream, "r") as archive:
            assert archive.read("word/media/large.jpg") == media_payload

    def test_save_to_same_binary_stream_updates_in_place(self):
        stream = BytesIO(build_docx(["Same stream"]))
        with DocxDocument.open(stream) as doc:
            doc.paragraphs[0].comment("in-stream", 0, 4)
            doc.save(stream)

        assert not stream.closed
        stream.seek(0)
        with DocxDocument.open(stream, keep_comments=True) as reopened:
            (comment,) = reopened.comments()
            assert (comment.text, comment.start, comment.end) == ("in-stream", 0, 4)

    def test_close_is_idempotent_and_blocks_subsequent_archive_access(
        self, tmp_path: Path
    ):
        path = tmp_path / "closed.docx"
        path.write_bytes(build_docx(["Hello"]))
        doc = DocxDocument.open(path)
        doc.close()
        doc.close()
        with pytest.raises(ValueError, match="closed"):
            doc.render()
        with pytest.raises(ValueError, match="closed"):
            doc.save(tmp_path / "out.docx")

    def test_open_and_save_reject_raw_bytes(self):
        raw = build_docx(["Hello"])
        with pytest.raises(TypeError, match="parse"):
            DocxDocument.open(raw)  # type: ignore[arg-type, ty:invalid-argument-type]
        doc = DocxDocument.parse(raw)
        with pytest.raises(TypeError, match="render"):
            doc.save(raw)  # type: ignore[arg-type, ty:invalid-argument-type]

    def test_failed_open_closes_archive_on_invalid_docx(self, tmp_path: Path):
        broken = tmp_path / "broken.docx"
        broken.write_bytes(write_parts({"other.xml": b"<root/>"}))
        with pytest.raises(KeyError):
            DocxDocument.open(broken)
