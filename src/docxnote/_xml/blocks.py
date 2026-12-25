"""Block traversal through transparent content controls."""

from collections.abc import Iterator

from lxml import etree

from .tags import BLOCK_TAGS, W_SDT, W_SDT_CONTENT


def iter_block_elements(container: etree._Element) -> Iterator[etree._Element]:
    """Yield paragraphs and tables without descending into their contents."""
    for child in container:
        tag = child.tag
        if tag in BLOCK_TAGS:
            yield child
        elif tag == W_SDT:
            content = child.find(W_SDT_CONTENT)
            if content is not None:
                yield from iter_block_elements(content)
