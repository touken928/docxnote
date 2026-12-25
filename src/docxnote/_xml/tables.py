"""Single-pass table grid parser using precomputed Clark tags."""

from dataclasses import dataclass
from typing import Literal

from lxml import etree

from .tags import (
    W_GRID_AFTER,
    W_GRID_BEFORE,
    W_GRID_COL,
    W_GRID_SPAN,
    W_TBL_GRID,
    W_TC,
    W_TC_PR,
    W_TR,
    W_TR_PR,
    W_V_MERGE,
    W_VAL,
)


@dataclass(frozen=True, slots=True)
class CellSpec:
    element: etree._Element
    colspan: int
    merge: Literal["restart", "continue"] | None


@dataclass(frozen=True, slots=True)
class RowSpec:
    before: int
    after: int
    cells: tuple[CellSpec, ...]

    @property
    def width(self) -> int:
        return self.before + sum(cell.colspan for cell in self.cells) + self.after


@dataclass(eq=False, slots=True)
class CellRegion:
    """One merge origin shared by all covered coordinates during grid parsing."""

    element: etree._Element | None
    row: int
    col: int
    colspan: int = 1
    rowspan: int = 1

    def extend_to(self, bottom: int) -> None:
        if bottom - self.row > self.rowspan:
            self.rowspan = bottom - self.row


def _parse_int(value: str | None, default: int, *, minimum: int = 0) -> int:
    if not value:
        return default
    try:
        parsed = int(value)
    except ValueError:
        return default
    return parsed if parsed >= minimum else default


def _parse_row(row: etree._Element) -> RowSpec:
    before = 0
    after = 0
    cells: list[CellSpec] = []
    for child in row:
        tag = child.tag
        if tag == W_TR_PR:
            for prop in child:
                prop_tag = prop.tag
                if prop_tag == W_GRID_BEFORE:
                    before = _parse_int(prop.get(W_VAL), 0)
                elif prop_tag == W_GRID_AFTER:
                    after = _parse_int(prop.get(W_VAL), 0)
        elif tag == W_TC:
            colspan = 1
            merge: Literal["restart", "continue"] | None = None
            tc_pr = child.find(W_TC_PR)
            if tc_pr is not None:
                for prop in tc_pr:
                    prop_tag = prop.tag
                    if prop_tag == W_GRID_SPAN:
                        colspan = _parse_int(prop.get(W_VAL), 1, minimum=1)
                    elif prop_tag == W_V_MERGE:
                        merge = (
                            "restart" if prop.get(W_VAL) == "restart" else "continue"
                        )
            cells.append(CellSpec(child, colspan, merge))
    return RowSpec(before, after, tuple(cells))


def parse_table_grid(table: etree._Element) -> tuple[tuple[CellRegion, ...], ...]:
    """Return a rectangular matrix, sharing regions across merged coordinates.

    tblGrid defines logical width when present. Missing row coordinates are
    synthetic one-cell regions; merges cannot continue across omitted lanes.
    """
    rows: list[RowSpec] = []
    grid_width: int | None = None
    for child in table:
        tag = child.tag
        if tag == W_TR:
            rows.append(_parse_row(child))
        elif tag == W_TBL_GRID and grid_width is None:
            grid_width = sum(1 for col in child if col.tag == W_GRID_COL)
    if not rows:
        return ()

    width = grid_width if grid_width is not None else max(row.width for row in rows)
    active_merges: dict[int, CellRegion] = {}
    row_maps: list[dict[int, CellRegion]] = []
    for row_index, row in enumerate(rows):
        row_end = width - row.after
        if active_merges:
            active_merges = {
                col: origin
                for col, origin in active_merges.items()
                if row.before <= col < row_end
            }
        row_map: dict[int, CellRegion] = {}
        col = row.before
        for cell in row.cells:
            origin = active_merges.get(col) if cell.merge == "continue" else None
            if origin is None:
                origin = CellRegion(cell.element, row_index, col, cell.colspan)
            else:
                origin.extend_to(row_index + 1)
            for lane in range(col, col + cell.colspan):
                row_map[lane] = origin
                if cell.merge == "restart":
                    active_merges[lane] = origin
                elif cell.merge is None:
                    active_merges.pop(lane, None)
            col += cell.colspan
        # Preserve fallback for a merge lane with no explicit continuation cell,
        # without filling gridBefore/gridAfter coordinates.
        for col, origin in active_merges.items():
            if col not in row_map:
                origin.extend_to(row_index + 1)
                row_map[col] = origin
        if grid_width is None and row_map:
            width = max(width, max(row_map) + 1)
        row_maps.append(row_map)

    return tuple(
        tuple(
            row_map.get(col) or CellRegion(None, row_index, col) for col in range(width)
        )
        for row_index, row_map in enumerate(row_maps)
    )
