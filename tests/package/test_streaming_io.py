"""File-path and streaming I/O: open, save, in-place replacement, and chunked copy."""

from concurrent.futures import ThreadPoolExecutor
from io import BytesIO
from pathlib import Path
import threading
import zipfile

import pytest

from docxnote import DocxDocument
from tests.support.docx import build_docx, write_parts


def _docx_with_large_media(text: str = "Hello streaming world") -> tuple[bytes, bytes]:
    source = build_docx([text])
    # >256 KiB so the chunked streaming copy path is exercised.
    media_payload = b"\xff\xd8\xff\xe0" + (bytes(range(256)) * 2048)
    buf = BytesIO()
    with (
        zipfile.ZipFile(BytesIO(source), "r") as zin,
        zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout,
    ):
        for info in zin.infolist():
            zout.writestr(info, zin.read(info.filename))
        zout.writestr(
            zipfile.ZipInfo("word/media/large.jpg"),
            media_payload,
            compress_type=zipfile.ZIP_STORED,
        )
    return buf.getvalue(), media_payload


def test_open_and_save_different_path_streams_large_media(tmp_path: Path):
    raw, media_payload = _docx_with_large_media()
    src = tmp_path / "input.docx"
    dst = tmp_path / "output.docx"
    src.write_bytes(raw)

    with DocxDocument.open(src, keep_comments=False) as doc:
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


def test_save_in_place_replaces_atomically_and_allows_continued_operations(
    tmp_path: Path,
):
    raw, media_payload = _docx_with_large_media("ABCDEFGH")
    path = tmp_path / "in_place.docx"
    path.write_bytes(raw)

    with DocxDocument.open(path, keep_comments=True) as doc:
        doc.paragraphs[0].comment("first", 0, 3)
        doc.save(path)
        # Archive handle should remain usable after in-place save.
        doc.paragraphs[0].comment("second", 4, 8)
        doc.save(path)
        rendered = doc.render()

    # No stray temp files left in parent directory.
    assert [p.name for p in tmp_path.iterdir()] == ["in_place.docx"]
    for source in (path.read_bytes(), rendered):
        with zipfile.ZipFile(BytesIO(source), "r") as archive:
            assert archive.read("word/media/large.jpg") == media_payload
        reopened = DocxDocument.parse(source, keep_comments=True)
        assert [(c.text, c.start, c.end) for c in reopened.comments()] == [
            ("first", 0, 3),
            ("second", 4, 8),
        ]


def test_open_and_save_binary_streams_preserve_caller_ownership():
    raw, media_payload = _docx_with_large_media("Stream test")
    input_stream = BytesIO(raw)
    output_stream = BytesIO()

    with DocxDocument.open(input_stream) as doc:
        doc.paragraphs[0].comment("streamed", 0, 6)
        doc.save(output_stream)

    # Caller-supplied streams must remain open after DocxDocument closes.
    assert not input_stream.closed
    assert not output_stream.closed

    output_stream.seek(0)
    with DocxDocument.open(output_stream, keep_comments=True) as reopened:
        (comment,) = reopened.comments()
        assert (comment.text, comment.start, comment.end) == ("streamed", 0, 6)
    with zipfile.ZipFile(output_stream, "r") as archive:
        assert archive.read("word/media/large.jpg") == media_payload


def test_save_to_same_binary_stream_updates_stream_in_place():
    raw = build_docx(["Same stream"])
    stream = BytesIO(raw)

    with DocxDocument.open(stream) as doc:
        doc.paragraphs[0].comment("in-stream", 0, 4)
        doc.save(stream)

    assert not stream.closed
    stream.seek(0)
    with DocxDocument.open(stream, keep_comments=True) as reopened:
        (comment,) = reopened.comments()
        assert (comment.text, comment.start, comment.end) == ("in-stream", 0, 4)


def test_close_is_idempotent_and_blocks_subsequent_archive_operations(tmp_path: Path):
    path = tmp_path / "closed.docx"
    path.write_bytes(build_docx(["Hello"]))
    doc = DocxDocument.open(path)
    doc.close()
    doc.close()  # Idempotent.
    with pytest.raises(ValueError, match="closed"):
        doc.render()
    with pytest.raises(ValueError, match="closed"):
        doc.save(tmp_path / "out.docx")


def test_open_and_save_reject_raw_bytes_with_clear_type_error():
    raw = build_docx(["Hello"])
    with pytest.raises(TypeError, match="parse"):
        DocxDocument.open(raw)  # type: ignore[arg-type, ty:invalid-argument-type]
    doc = DocxDocument.parse(raw)
    with pytest.raises(TypeError, match="render"):
        doc.save(raw)  # type: ignore[arg-type, ty:invalid-argument-type]


def test_failed_open_closes_archive_on_invalid_docx(tmp_path: Path):
    broken = tmp_path / "broken.docx"
    broken.write_bytes(write_parts({"other.xml": b"<root/>"}))
    with pytest.raises(KeyError):
        DocxDocument.open(broken)


def test_concurrent_save_and_comment_produce_consistent_files(tmp_path: Path):
    src = tmp_path / "concurrent.docx"
    src.write_bytes(build_docx(["ABCDEFGHIJ"]))
    barrier = threading.Barrier(2)

    with DocxDocument.open(src) as doc:
        paragraph = doc.paragraphs[0]

        def writer():
            barrier.wait(timeout=5)
            for idx in range(20):
                paragraph.comment(str(idx), idx % 9, idx % 9 + 1)

        def saver():
            barrier.wait(timeout=5)
            for idx in range(10):
                out = tmp_path / f"snap_{idx}.docx"
                doc.save(out)
                with DocxDocument.open(out, keep_comments=True) as snap:
                    comments = snap.comments()
                    assert len({c.path for c in comments}) == len(comments)
                    assert {int(c.text) for c in comments} == set(range(len(comments)))

        with ThreadPoolExecutor(max_workers=2) as pool:
            f1 = pool.submit(writer)
            f2 = pool.submit(saver)
            f1.result(timeout=10)
            f2.result(timeout=10)
        assert len(doc.comments()) == 20
