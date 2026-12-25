"""Precomputed OOXML Clark-notation tags and shared lxml parser settings."""

from lxml import etree

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
}
W = "{" + NS["w"] + "}"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# Disable libxml2 xml:id hash table construction for faster document parsing.
XML_PARSER = etree.XMLParser(collect_ids=False)

W_BODY = W + "body"
W_P = W + "p"
W_TBL = W + "tbl"
W_SDT = W + "sdt"
W_SDT_CONTENT = W + "sdtContent"

W_TR = W + "tr"
W_TR_PR = W + "trPr"
W_TC = W + "tc"
W_TC_PR = W + "tcPr"
W_TBL_GRID = W + "tblGrid"
W_GRID_COL = W + "gridCol"
W_GRID_SPAN = W + "gridSpan"
W_GRID_BEFORE = W + "gridBefore"
W_GRID_AFTER = W + "gridAfter"
W_V_MERGE = W + "vMerge"

W_R = W + "r"
W_R_PR = W + "rPr"
W_T = W + "t"
W_TAB = W + "tab"
W_BR = W + "br"

W_COMMENTS = W + "comments"
W_COMMENT = W + "comment"
W_COMMENT_START = W + "commentRangeStart"
W_COMMENT_END = W + "commentRangeEnd"
W_COMMENT_REF = W + "commentReference"

W_ID = W + "id"
W_VAL = W + "val"
W_AUTHOR = W + "author"
W_DATE = W + "date"
W_INITIALS = W + "initials"

W_P_PR = W + "pPr"
W_SDT_PR = W + "sdtPr"
W_SDT_END_PR = W + "sdtEndPr"
W_BOOKMARK_START = W + "bookmarkStart"
W_BOOKMARK_END = W + "bookmarkEnd"
W_PROOF_ERR = W + "proofErr"

BLOCK_TAGS = frozenset((W_P, W_TBL))
MARKER_TAGS = frozenset((W_COMMENT_START, W_COMMENT_END))
INLINE_LEAF_TAGS = frozenset((W_R, W_COMMENT_START, W_COMMENT_END))
INLINE_SKIP_TAGS = frozenset(
    (
        W_P_PR,
        W_SDT_PR,
        W_SDT_END_PR,
        W_BOOKMARK_START,
        W_BOOKMARK_END,
        W_PROOF_ERR,
        W_R_PR,
    )
)
