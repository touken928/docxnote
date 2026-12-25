"""Host-paragraph text extraction, run sizing, and single-pass multi-way run splitting."""

from collections.abc import Iterator
from copy import deepcopy

from lxml import etree

from .tags import (
    INLINE_LEAF_TAGS,
    INLINE_SKIP_TAGS,
    W_BR,
    W_R,
    W_R_PR,
    W_T,
    W_TAB,
    XML_SPACE,
)


def iter_inline_elements(container: etree._Element) -> Iterator[etree._Element]:
    """Walk inline wrappers, stopping at w:r runs and comment range markers.

    A run is a leaf in the host paragraph's coordinate system so embedded
    drawings and text boxes cannot affect host coordinates or markers.
    """
    for child in container:
        tag = child.tag
        if tag in INLINE_LEAF_TAGS:
            yield child
        elif tag not in INLINE_SKIP_TAGS:
            yield from iter_inline_elements(child)


def iter_runs(container: etree._Element) -> Iterator[etree._Element]:
    """Yield host-paragraph w:r elements in document order."""
    for child in container:
        tag = child.tag
        if tag == W_R:
            yield child
        elif tag not in INLINE_LEAF_TAGS and tag not in INLINE_SKIP_TAGS:
            yield from iter_runs(child)


def run_text(run: etree._Element) -> str:
    """Extract direct text contributions (w:t, w:tab, w:br) from one run."""
    parts: list[str] = []
    for child in run:
        tag = child.tag
        if tag == W_T:
            text = child.text
            if text:
                parts.append(text)
        elif tag == W_TAB:
            parts.append("\t")
        elif tag == W_BR:
            parts.append("\n")
    return "".join(parts)


def run_text_length(run: etree._Element) -> int:
    """Return the visible character length of one run without allocating strings."""
    total = 0
    for child in run:
        tag = child.tag
        if tag == W_T:
            text = child.text
            if text:
                total += len(text)
        elif tag == W_TAB or tag == W_BR:
            total += 1
    return total


def extract_paragraph_text(element: etree._Element) -> tuple[str, bool]:
    """Return ``(text, has_runs)`` for a host paragraph in a single traversal."""
    parts: list[str] = []
    has_runs = False
    for run in iter_runs(element):
        has_runs = True
        for child in run:
            tag = child.tag
            if tag == W_T:
                text = child.text
                if text:
                    parts.append(text)
            elif tag == W_TAB:
                parts.append("\t")
            elif tag == W_BR:
                parts.append("\n")
    return "".join(parts), has_runs


def set_text(element: etree._Element, text: str) -> None:
    """Preserve leading/trailing whitespace when Word reads a w:t node."""
    element.text = text
    if text != text.strip():
        element.set(XML_SPACE, "preserve")


def split_run_multi(run: etree._Element, local_splits: list[int]) -> None:
    """Split a run at sorted interior offsets in one pass without copying drawings.

    Each non-rPr child is moved directly into its target fragment; only w:rPr
    and w:t nodes that actually cross a split point are copied.
    """
    num_splits = len(local_splits)
    attrib = dict(run.attrib)
    nsmap = run.nsmap
    fragments = [
        etree.Element(run.tag, attrib=attrib, nsmap=nsmap)
        for _ in range(num_splits + 1)
    ]

    frag_idx = 0
    position = 0
    for child in list(run):
        tag = child.tag
        if tag == W_R_PR:
            if len(fragments[0]):
                fragments[0].insert(0, child)
            else:
                fragments[0].append(child)
            for fragment in fragments[1:]:
                prop_copy = deepcopy(child)
                if len(fragment):
                    fragment.insert(0, prop_copy)
                else:
                    fragment.append(prop_copy)
            continue

        if tag == W_T:
            text = child.text or ""
            length = len(text)
            while frag_idx < num_splits and position >= local_splits[frag_idx]:
                frag_idx += 1
            if length == 0:
                fragments[frag_idx].append(child)
                continue
            end_pos = position + length
            if frag_idx >= num_splits or end_pos <= local_splits[frag_idx]:
                fragments[frag_idx].append(child)
            else:
                cursor = 0
                while True:
                    if frag_idx < num_splits and local_splits[frag_idx] < end_pos:
                        cut = local_splits[frag_idx] - position
                        part = text[cursor:cut]
                        if part:
                            node = deepcopy(child)
                            set_text(node, part)
                            fragments[frag_idx].append(node)
                        cursor = cut
                        frag_idx += 1
                    else:
                        part = text[cursor:]
                        if part:
                            set_text(child, part)
                            fragments[frag_idx].append(child)
                        break
            position = end_pos
        elif tag == W_TAB or tag == W_BR:
            while frag_idx < num_splits and position >= local_splits[frag_idx]:
                frag_idx += 1
            fragments[frag_idx].append(child)
            position += 1
        else:
            # Zero-width drawings, symbols, fields, and references stay on the
            # side of the boundary matching their position in the original run.
            while frag_idx < num_splits and position >= local_splits[frag_idx]:
                frag_idx += 1
            fragments[frag_idx].append(child)

    for fragment in fragments:
        run.addprevious(fragment)
    parent = run.getparent()
    assert parent is not None
    parent.remove(run)
