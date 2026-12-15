"""122 Structure/Freeze panes set.

Rule (rubric_9 #122): Scrollable tabular sheets must have freeze panes set so
labels and headers remain visible when scrolling, and no non-inherited sheet
may lock an excessive portion of the screen (rows_pt > 300.0 pt or
cols_chars > 200.0 chars, matching workbook_properties.FREEZE_MAX_ROWS_PT /
FREEZE_MAX_COLS_CHARS).

Exemptions for missing freeze panes:
  1. Non-visible (hidden / veryHidden) sheets (graded under #92).
  2. Inherited starting-workbook sheets whose populated extent did not grow
     materially (pop_rows <= start_rows + 5 and pop_cols <= start_cols + 2),
     plus Instructions and Questions/Q&A sheets (detected by name or role).
  3. Meta / narrative / reference tabs (Cover, Contents/TOC, Change Log,
     Glossary, Notes, Title, Readme, How to Use).
  4. Narrow vertical multi-section commentary/control sheets (Summary,
     Executive Summary, Assumptions, Inputs, Drivers, Checks, Error Checks,
     Cases) when pop_cols <= 14 (require freeze panes when pop_cols > 14).
  5. Compact sheets of any kind that fit comfortably on one screen
     (pop_rows <= 40 AND pop_cols <= 14).
"""

from __future__ import annotations

import os
import re

from ..core.package import Package
from ..core.refs import index_to_col, location
from ..core.sheet import SheetContext, SheetStream
from ..errors import GradingError
from ._align_common import is_exempt_sheet_name, is_qa_sheet_by_role
from .base import Check

FREEZE_MAX_ROWS_PT = 300.0
FREEZE_MAX_COLS_CHARS = 200.0
COMPACT_MAX_ROWS = 40
COMPACT_MAX_COLS = 14

_META_EXEMPT_NAMES = frozenset({
        "cover",
        "cover sheet",
        "contents",
        "toc",
        "table of contents",
        "change log",
        "changelog",
        "version history",
        "glossary",
        "notes",
        "title",
        "readme",
        "how to use",
        "how to use this model",
        "overview",
        "legend",
        "about",
})

_NARROW_MULTISECTION_NAMES = frozenset({
        "summary",
        "executive summary",
        "exec summary",
        "assumptions",
        "assumption",
        "inputs",
        "drivers",
        "checks",
        "error checks",
        "error check",
        "cases",
})

_RE_NORM_SEP = re.compile(r"[_\-\s]+")


def _norm_sheet_name(name: str) -> str:
    return _RE_NORM_SEP.sub(" ", (name or "").strip().casefold())


def _is_populated_cell(cell) -> bool:
    if cell.is_blank:
        return False
    if cell.is_formula_result:
        return True
    if cell.t in ("s", "str", "inlineStr"):
        val = cell.value
        if isinstance(val, str) and not val.strip():
            return False
    return True


def _pane_freeze_info(head):
    """Returns (n_rows, n_cols, freeze_cell) or None if sheet has no freeze."""
    view = head.view
    pane = view.pane if view is not None else None
    if pane is None or pane.state not in ("frozen", "frozenSplit"):
        return None
    n_rows = int(round(pane.y_split or 0.0))
    n_cols = int(round(pane.x_split or 0.0))
    if n_rows <= 0 and n_cols <= 0:
        return None
    cell_ref = f"{index_to_col(n_cols + 1)}{n_rows + 1}"
    return n_rows, n_cols, cell_ref


def _load_starting_sheet_extents(wb) -> dict[str, dict]:
    """Returns {sheet_name: {pop_rows, pop_cols, freeze}} for starting wb."""
    cached = getattr(wb, "_starting_freeze_cache", None)
    if cached is not None:
        return cached
    out: dict[str, dict] = {}
    path = (getattr(wb, "task_meta", None) or {}).get("starting_workbook_path")
    if not path or not isinstance(path, str) or not os.path.isfile(path):
        wb._starting_freeze_cache = out
        return out
    pkg = None
    try:
        pkg = Package.open(path)
        if not pkg.is_spreadsheetml:
            wb._starting_freeze_cache = out
            return out
        for info in pkg.sheets:
            if info.kind not in ("worksheet", "dialogsheet", "macrosheet"):
                continue
            if not info.part:
                continue
            pop = [0, 0]

            def _on_cell(cell, p=pop):
                if not _is_populated_cell(cell):
                    return
                if cell.row > p[0]:
                    p[0] = cell.row
                if cell.col > p[1]:
                    p[1] = cell.col

            ctx = SheetContext(info.name, pkg)
            with SheetStream(pkg, info) as stream:
                head = stream.read_head()
                stream.read_body(None, _on_cell, ctx)
            out[info.name] = {
                    "pop_rows": pop[0],
                    "pop_cols": pop[1],
                    "freeze": _pane_freeze_info(head),
            }
    except Exception:  # noqa: BLE001
        out = {}
    finally:
        if pkg is not None:
            try:
                pkg.close()
            except Exception:  # noqa: BLE001
                pass
    wb._starting_freeze_cache = out
    return out


class C122(Check):
    number = 122
    key = "Structure/Freeze panes set"
    needs_cells = True
    needs_rows = True
    needs_values = False
    sheet_kinds = ("worksheet", "dialogsheet", "macrosheet")

    def start(self, wb):
        super().start(wb)
        self._starting = _load_starting_sheet_extents(wb)
        self._n_sheets_checked = 0
        self._exempt_sheets: list[str] = []
        self._frozen_sheets: list[str] = []
        self._excessive_sheets: list[str] = []
        self._missing_sheets: list[str] = []

    def sheet_start(self, head):
        if head.state != "visible":
            self._exempt_sheets.append(f"{head.name} (hidden)")
            return False
        self._freeze = _pane_freeze_info(head)
        self._frozen_row_dims: dict[int, tuple[bool, float | None]] = {}
        self._pop_rows = 0
        self._pop_cols = 0
        self._top_texts: dict[tuple[int, int], str] = {}
        return None

    def row(self, row):
        if self._freeze is not None and row.r <= self._freeze[0]:
            self._frozen_row_dims[row.r] = (bool(row.hidden), row.ht)

    def cell(self, cell):
        if not _is_populated_cell(cell):
            return
        if cell.row > self._pop_rows:
            self._pop_rows = cell.row
        if cell.col > self._pop_cols:
            self._pop_cols = cell.col
        if (
                not cell.is_formula_result
                and cell.t in ("s", "str", "inlineStr")
                and cell.row <= 10
                and cell.col <= 6
        ):
            val = cell.value
            if isinstance(val, str) and val.strip():
                self._top_texts[(cell.row, cell.col)] = val.strip()

    def sheet_end(self, head, tail):
        del tail
        if not hasattr(self, "_freeze"):
            return
        self._n_sheets_checked += 1
        start_info = self._starting.get(head.name)

        # Check 1: Excessive freeze pane on any visible non-inherited sheet.
        if self._freeze is not None:
            n_rows, n_cols, freeze_ref = self._freeze
            self._frozen_sheets.append(f"{head.name}!{freeze_ref}")
            if start_info is not None and start_info.get("freeze") == self._freeze:
                del self._freeze
                return
            default_h = float(head.format.default_row_height or 15.0)
            rows_pt = 0.0
            for r in range(1, n_rows + 1):
                dim = self._frozen_row_dims.get(r)
                if dim is not None:
                    is_hidden, ht = dim
                    if is_hidden:
                        continue
                    rows_pt += float(ht) if ht is not None and ht > 0 else default_h
                else:
                    rows_pt += default_h
            default_w = float(head.format.default_col_width or 8.43)
            cols_chars = 0.0
            for c in range(1, n_cols + 1):
                ci = head.col_info(c)
                if ci is not None and ci.hidden:
                    continue
                w = ci.width if ci is not None and ci.width is not None else default_w
                cols_chars += float(w)
            over = []
            if rows_pt > FREEZE_MAX_ROWS_PT:
                over.append(f"{rows_pt:.0f} pt of rows (>{FREEZE_MAX_ROWS_PT:.0f} pt)")
            if cols_chars > FREEZE_MAX_COLS_CHARS:
                over.append(
                        f"{cols_chars:.0f} chars of columns (>{FREEZE_MAX_COLS_CHARS:.0f}"
                        " chars)"
                )
            if over:
                self._excessive_sheets.append(head.name)
                self.add_mistake(
                        location(head.name, freeze_ref),
                        f"Excessive freeze panes at {freeze_ref} on sheet '{head.name}':"
                        f" locks {' and '.join(over)}, blocking scrolling.",
                )
            del self._freeze
            return

        # Check 2: Missing freeze panes on scrollable tabular sheets.
        pop_r, pop_c = self._pop_rows, self._pop_cols
        norm = _norm_sheet_name(head.name)
        if is_exempt_sheet_name(head.name) or is_qa_sheet_by_role(
                head.name, self._top_texts
        ):
            self._exempt_sheets.append(head.name)
            del self._freeze
            return
        if (
                start_info is not None
                and pop_r <= start_info["pop_rows"] + 5
                and pop_c <= start_info["pop_cols"] + 2
        ):
            self._exempt_sheets.append(f"{head.name} (inherited)")
            del self._freeze
            return
        if norm in _META_EXEMPT_NAMES:
            self._exempt_sheets.append(head.name)
            del self._freeze
            return
        if norm in _NARROW_MULTISECTION_NAMES and pop_c <= COMPACT_MAX_COLS:
            self._exempt_sheets.append(f"{head.name} ({pop_r}x{pop_c})")
            del self._freeze
            return
        if pop_r <= COMPACT_MAX_ROWS and pop_c <= COMPACT_MAX_COLS:
            self._exempt_sheets.append(f"{head.name} ({pop_r}x{pop_c})")
            del self._freeze
            return

        self._missing_sheets.append(f"{head.name} ({pop_r}x{pop_c})")
        self.add_mistake(
                location(head.name, "A1"),
                f"Scrollable tabular sheet '{head.name}' ({pop_r}x{pop_c} populated"
                " cells) has no freeze panes set.",
        )
        del self._freeze

    def finish(self) -> dict:
        stats = {
                "n_sheets_checked": self._n_sheets_checked,
                "frozen_sheets": self._frozen_sheets,
                "exempt_sheets": self._exempt_sheets,
                "excessive_sheets": self._excessive_sheets,
                "missing_sheets": self._missing_sheets,
        }
        return self.verdict(
                f"Freeze panes are properly configured across {self._n_sheets_checked}"
                " visible sheet(s).",
                "{n} sheet(s) have missing or excessive freeze panes"
                f" (missing: {self._missing_sheets or 'none'};"
                f" excessive: {self._excessive_sheets or 'none'}).",
                stats,
        )
