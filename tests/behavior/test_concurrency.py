"""Thread-safety guarantees for concurrent comments, resolve, render, and save."""

import threading
from concurrent.futures import ThreadPoolExecutor
from io import BytesIO
from pathlib import Path

import pytest

from docxnote import DocxDocument
from tests.helpers.docx import build_docx, reopen


@pytest.fixture
def document():
    return DocxDocument.parse(build_docx(["ABCDEFGHIJ", "Second paragraph"]))


class TestConcurrency:
    def test_concurrent_comments_keep_unique_ids_and_exact_ranges(self, document):
        paragraph = document.paragraphs[0]

        def add(index):
            start = index % 9
            paragraph.comment(str(index), start, start + 1, author=f"a{index}")

        with ThreadPoolExecutor(max_workers=8) as pool:
            list(pool.map(add, range(40)))
        comments = reopen(document).comments()
        assert len({c.path for c in comments}) == len(comments) == 40
        assert {c.text: (c.start, c.end, c.author) for c in comments} == {
            str(index): (index % 9, index % 9 + 1, f"a{index}") for index in range(40)
        }

    def test_concurrent_render_never_observes_partial_anchors(self, document):
        paragraph = document.paragraphs[0]
        start = threading.Barrier(2)

        def add_many():
            start.wait(timeout=5)
            for index in range(30):
                paragraph.comment(str(index), index % 9, index % 9 + 1)

        def render_many():
            start.wait(timeout=5)
            for _ in range(20):
                snapshot = reopen(document)
                comments = snapshot.comments()
                assert len({c.path for c in comments}) == len(comments)
                assert {int(c.text) for c in comments} == set(range(len(comments)))
                assert all(
                    (c.start, c.end) == (int(c.text) % 9, int(c.text) % 9 + 1)
                    for c in comments
                )

        with ThreadPoolExecutor(max_workers=2) as pool:
            futures = [pool.submit(add_many), pool.submit(render_many)]
            for future in futures:
                future.result(timeout=10)
        assert len(document.comments()) == 30

    def test_concurrent_resolve_and_comment_share_canonical_views(self, document):
        barrier = threading.Barrier(4)

        def worker(worker_id):
            barrier.wait(timeout=5)
            para = document.resolve("p:0")
            assert para is document.paragraphs[0]
            para.comment(f"w{worker_id}", worker_id, worker_id + 1)
            return len(document.comments())

        with ThreadPoolExecutor(max_workers=4) as pool:
            results = list(pool.map(worker, range(4)))
        assert max(results) == 4
        assert len(document.comments()) == 4

    def test_concurrent_save_and_comment_produce_consistent_files(self, tmp_path: Path):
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
                        assert {int(c.text) for c in comments} == set(
                            range(len(comments))
                        )

            with ThreadPoolExecutor(max_workers=2) as pool:
                f1 = pool.submit(writer)
                f2 = pool.submit(saver)
                f1.result(timeout=10)
                f2.result(timeout=10)
            assert len(doc.comments()) == 20

    def test_streaming_save_does_not_block_concurrent_reads_or_comments(self, document):
        # Warm cached structural properties so both fast-path and locked ops are tested.
        _ = document.blocks
        _ = document.paragraphs
        writing_started = threading.Event()
        allow_finish = threading.Event()

        class GatedStream(BytesIO):
            def write(self, b):
                writing_started.set()
                assert allow_finish.wait(timeout=5)
                return super().write(b)

        output = GatedStream()
        worker = threading.Thread(target=document.save, args=(output,), daemon=True)
        worker.start()
        try:
            assert writing_started.wait(timeout=5)
            # While save() is blocked in ZIP I/O, reads and new comments must not block.
            assert document.blocks[0] is document.paragraphs[0]
            assert document.resolve("p:0") is document.paragraphs[0]
            added = document.paragraphs[0].comment("during save", 0, 4)
            assert added.path == "p:0#0"
        finally:
            allow_finish.set()
            worker.join(timeout=5)

        assert not worker.is_alive()
        # Snapshot saved before the concurrent comment must remain clean and valid.
        output.seek(0)
        with DocxDocument.open(output, keep_comments=True) as saved:
            assert saved.comments() == ()
        # And the comment added during save is still present on the live document.
        assert [c.text for c in document.comments()] == ["during save"]
