"""Normalized table grid specifications, bounds validation, and column width scaling."""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True, slots=True)
class TableCellSpec:
    """Single origin cell inside a generic table grid."""

    r: int
    c: int
    rs: int = 1
    cs: int = 1
    lines: tuple[str, ...] = ()
    align: str | None = None
    bold: bool = False
    images: tuple[str, ...] = ()


@dataclass(frozen=True, slots=True)
class TableSpec:
    """Normalized table grid specification ready for rendering."""

    ncols: int
    nrows: int
    header_rows: int
    cells: tuple[TableCellSpec, ...]


@dataclass(frozen=True, slots=True)
class TableRenderRequest:
    """One table rendering job for `render_tables_parallel`."""

    spec: TableSpec | Mapping[str, object]
    out_path: Path


@dataclass(frozen=True, slots=True)
class TableRenderResult:
    """Outcome for one rendered table image."""

    out_path: Path
    size: tuple[int, int]
    missing_images: tuple[str, ...] = ()


def _as_int(value: object, default: int = 0) -> int:
    return int(value) if isinstance(value, (int, float, str)) else default


def _as_str_tuple(value: object) -> tuple[str, ...]:
    if isinstance(value, Sequence) and not isinstance(value, (str, bytes)):
        return tuple(str(item) for item in value)
    return ()


def _parse_cell(raw: object) -> TableCellSpec:
    if isinstance(raw, TableCellSpec):
        return raw
    if not isinstance(raw, Mapping):
        raise ValueError("invalid table cell spec")
    align_val = raw.get("align")
    return TableCellSpec(
        r=_as_int(raw.get("r")),
        c=_as_int(raw.get("c")),
        rs=_as_int(raw.get("rs"), 1),
        cs=_as_int(raw.get("cs"), 1),
        lines=_as_str_tuple(raw.get("lines")),
        align=str(align_val) if isinstance(align_val, str) else None,
        bold=bool(raw.get("bold", False)),
        images=_as_str_tuple(raw.get("images")),
    )


def normalize_table_spec(spec: TableSpec | Mapping[str, object]) -> TableSpec:
    """Convert a `TableSpec` or raw mapping into a validated `TableSpec`."""
    if isinstance(spec, TableSpec):
        table = spec
    else:
        raw_cells = spec.get("cells")
        if not isinstance(raw_cells, Sequence) or isinstance(raw_cells, (str, bytes)):
            raise ValueError("empty table spec")
        cells = tuple(_parse_cell(item) for item in raw_cells)
        table = TableSpec(
            ncols=_as_int(spec.get("ncols"), 0),
            nrows=_as_int(spec.get("nrows"), 0),
            header_rows=max(0, _as_int(spec.get("header_rows"), 0)),
            cells=cells,
        )
    validate_table_spec(table)
    return table


def _cell_within_bounds(cell: TableCellSpec, nrows: int, ncols: int) -> bool:
    if cell.r < 0 or cell.c < 0 or cell.rs < 1 or cell.cs < 1:
        return False
    return cell.r + cell.rs <= nrows and cell.c + cell.cs <= ncols


def validate_table_spec(table: TableSpec) -> None:
    """Verify table dimensions, non-empty cells, and in-bounds cell spans."""
    if table.ncols <= 0 or table.nrows <= 0 or not table.cells:
        raise ValueError("empty table spec")
    for cell in table.cells:
        if not _cell_within_bounds(cell, table.nrows, table.ncols):
            raise ValueError("invalid table cell coordinates or span")


def scale_columns_to_max(
    widths: list[int],
    min_w: int,
    max_total: int,
) -> list[int]:
    """Scale column widths to fit within `max_total` after reserving `min_w` per column."""
    if sum(widths) <= max_total:
        return widths
    ncols = len(widths)
    if min_w * ncols >= max_total:
        return [min_w] * ncols
    budget = max_total - min_w * ncols
    excess = [max(0, w - min_w) for w in widths]
    total_excess = sum(excess)
    if total_excess <= 0:
        return [min_w] * ncols
    scaled = [min_w + (e * budget) // total_excess for e in excess]
    remainder = max_total - sum(scaled)
    order = sorted(
        range(ncols),
        key=lambda i: ((excess[i] * budget) % total_excess, excess[i]),
        reverse=True,
    )
    for idx in order[:remainder]:
        scaled[idx] += 1
    return scaled
