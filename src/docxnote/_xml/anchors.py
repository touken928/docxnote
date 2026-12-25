"""Single-pass comment range reading, batch anchor insertion, and stripping."""

from dataclasses import dataclass

from lxml import etree

from .tags import (
    INLINE_SKIP_TAGS,
    MARKER_TAGS,
    W_COMMENT_END,
    W_COMMENT_REF,
    W_COMMENT_START,
    W_ID,
    W_R,
)
from .text import iter_inline_elements, iter_runs, run_text_length, split_run_multi

_UNSUPPORTED_RANGE_DETAIL = (
    "; comment ranges that cross paragraphs or are left unclosed "
    "are not supported by the range view"
)


class UnsupportedCommentRangeError(ValueError):
    """A comment crosses paragraphs or lacks paired range markers.

    Only range views raise this error. Parsing and rendering can still preserve
    the original XML without interpreting its anchors.
    """


@dataclass(frozen=True, slots=True)
class CommentRange:
    comment_id: int
    start: int
    end: int
    sequence: int


@dataclass(frozen=True, slots=True)
class PendingAnchor:
    comment_id: int
    start: int
    end: int


def collect_comment_ranges(
    paragraph: etree._Element, path: str
) -> tuple[list[CommentRange], int]:
    """Collect closed ranges in start-marker order along with total text length."""
    ranges: list[CommentRange] = []
    open_starts: dict[int, tuple[int, int]] = {}
    position = 0
    sequence = 0
    for element in iter_inline_elements(paragraph):
        tag = element.tag
        if tag == W_R:
            position += run_text_length(element)
            continue
        raw_id = element.get(W_ID)
        if raw_id is None:
            continue
        try:
            comment_id = int(raw_id)
        except ValueError:
            continue
        if tag == W_COMMENT_START:
            if comment_id not in open_starts:
                open_starts[comment_id] = (position, sequence)
                sequence += 1
        elif tag == W_COMMENT_END:
            start_info = open_starts.pop(comment_id, None)
            if start_info is None:
                raise UnsupportedCommentRangeError(
                    f"comment range {comment_id} on paragraph '{path}' has "
                    "a commentRangeEnd without a matching commentRangeStart "
                    f"in this paragraph{_UNSUPPORTED_RANGE_DETAIL}"
                )
            start_offset, start_seq = start_info
            ranges.append(CommentRange(comment_id, start_offset, position, start_seq))
    if open_starts:
        unclosed = ", ".join(str(comment_id) for comment_id in open_starts)
        raise UnsupportedCommentRangeError(
            f"comment range(s) [{unclosed}] on paragraph '{path}' "
            f"have no matching commentRangeEnd in this paragraph{_UNSUPPORTED_RANGE_DETAIL}"
        )
    ranges.sort(key=lambda item: (item.start, item.sequence))
    return ranges, position


def flush_comment_anchors(
    paragraph: etree._Element, pending: list[PendingAnchor]
) -> None:
    """Split boundary runs and insert all pending anchors in O(R + M log M)."""
    if not pending:
        return

    # Collect unique sorted split/insertion offsets and group boundary events.
    ends_at: dict[int, list[int]] = {}
    starts_at: dict[int, list[tuple[int, bool]]] = {}
    boundary_set: set[int] = set()
    for anchor in pending:
        boundary_set.add(anchor.start)
        boundary_set.add(anchor.end)
        if anchor.start == anchor.end:
            starts_at.setdefault(anchor.start, []).append((anchor.comment_id, True))
        else:
            starts_at.setdefault(anchor.start, []).append((anchor.comment_id, False))
            ends_at.setdefault(anchor.end, []).append(anchor.comment_id)

    split_points = sorted(boundary_set)
    num_points = len(split_points)

    # Pass 1: split every run that straddles one or more boundaries, once.
    offset = 0
    point_idx = 0
    runs = list(iter_runs(paragraph))
    for run in runs:
        length = run_text_length(run)
        if length == 0:
            continue
        run_end = offset + length
        while point_idx < num_points and split_points[point_idx] <= offset:
            point_idx += 1
        local_splits: list[int] = []
        while point_idx < num_points and split_points[point_idx] < run_end:
            local_splits.append(split_points[point_idx] - offset)
            point_idx += 1
        if local_splits:
            split_run_multi(run, local_splits)
        offset = run_end

    # Pass 2: compute subtree text lengths once, then splice all markers in O(1) each.
    lengths: dict[etree._Element, int] = {}
    _measure_subtrees(paragraph, lengths)

    placed = _place_in_container(
        paragraph, 0, 0, split_points, lengths, starts_at, ends_at
    )
    while placed < num_points:
        for marker in _build_boundary_nodes(split_points[placed], starts_at, ends_at):
            paragraph.append(marker)
        placed += 1


def _measure_subtrees(
    container: etree._Element, lengths: dict[etree._Element, int]
) -> int:
    total = 0
    for child in container:
        tag = child.tag
        if tag in MARKER_TAGS or tag in INLINE_SKIP_TAGS:
            continue
        if tag == W_R:
            length = run_text_length(child)
        else:
            length = _measure_subtrees(child, lengths)
        lengths[child] = length
        total += length
    return total


def _build_boundary_nodes(
    boundary: int,
    starts_at: dict[int, list[tuple[int, bool]]],
    ends_at: dict[int, list[int]],
) -> list[etree._Element]:
    nodes: list[etree._Element] = []
    # Close non-zero ranges ending here before opening ranges starting here.
    closing = ends_at.get(boundary)
    if closing:
        for comment_id in closing:
            attrib = {W_ID: str(comment_id)}
            nodes.append(etree.Element(W_COMMENT_END, attrib=attrib))
            ref_run = etree.Element(W_R)
            etree.SubElement(ref_run, W_COMMENT_REF, attrib=attrib)
            nodes.append(ref_run)
    opening = starts_at.get(boundary)
    if opening:
        for comment_id, is_zero_width in opening:
            attrib = {W_ID: str(comment_id)}
            nodes.append(etree.Element(W_COMMENT_START, attrib=attrib))
            if is_zero_width:
                nodes.append(etree.Element(W_COMMENT_END, attrib=attrib))
                ref_run = etree.Element(W_R)
                etree.SubElement(ref_run, W_COMMENT_REF, attrib=attrib)
                nodes.append(ref_run)
    return nodes


def _place_in_container(
    container: etree._Element,
    pos: int,
    point_idx: int,
    split_points: list[int],
    lengths: dict[etree._Element, int],
    starts_at: dict[int, list[tuple[int, bool]]],
    ends_at: dict[int, list[int]],
) -> int:
    num_points = len(split_points)
    for child in list(container):
        tag = child.tag
        if tag in MARKER_TAGS:
            continue
        length = lengths.get(child, 0)
        if length == 0:
            continue
        while point_idx < num_points and split_points[point_idx] <= pos:
            for marker in _build_boundary_nodes(
                split_points[point_idx], starts_at, ends_at
            ):
                child.addprevious(marker)
            point_idx += 1
        if point_idx >= num_points:
            return point_idx
        if tag != W_R and pos < split_points[point_idx] < pos + length:
            point_idx = _place_in_container(
                child, pos, point_idx, split_points, lengths, starts_at, ends_at
            )
            if point_idx >= num_points:
                return point_idx
        pos += length
    return point_idx


def strip_comment_markers(root: etree._Element) -> None:
    """Remove anchors throughout the XML in one C-level lxml pass."""
    markers = list(root.iter(W_COMMENT_START, W_COMMENT_END, W_COMMENT_REF))
    for element in markers:
        parent = element.getparent()
        if parent is None:
            continue
        if element.tag == W_COMMENT_REF:
            parent.remove(element)
            if len(parent) == 0 and parent.text is None and not parent.tail:
                grandparent = parent.getparent()
                if grandparent is not None:
                    grandparent.remove(parent)
        else:
            parent.remove(element)
