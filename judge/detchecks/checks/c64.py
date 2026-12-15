"""64 Formatting/Numbers right-aligned.

Rule (rubric_9 #64): Populated numeric cells must be right-aligned (Excel's
default General alignment renders numbers right-aligned and passes).

Exemptions:
  1. Instructions sheet and Questions/Q&A sheet (detected by name or role).
  2. Inherited starting-workbook cells whose alignment is unchanged.
  3. Default/General, right, and fill alignment.
  4. Centered period / calendar-year header rows above numeric columns
     (e.g., 2024, 2025, 1..10, or centered period dates in header rows).
  5. Centered row-index / ID / sequence-number / period-counter columns
     (monotonic 1..N integer series or columns labeled #, No., ID, Period,
     Payment #, Month, Row, Year, Case, Check #, Tab, Step, Seq).
  6. Centered binary/ternary indicator flags (0/1, +1/-1 in a flag column)
     and uniformly centered dedicated date columns (or dates on Change Log).
"""

from __future__ import annotations

from bisect import bisect_left
from collections import defaultdict
import re

from ..core import numfmt as N
from ..core.sheet import ExcelError
from ..errors import GradingError
from ._align_common import (
        cell_halign,
        has_nonwhite_fill,
        has_row_in_range,
        hidden_by_merge,
        is_changelog_sheet,
        is_date_format,
        is_exempt_sheet_name,
        is_plain_integer_format,
        is_qa_sheet_by_role,
        load_starting_alignments,
        nearest_row_before,
        resolve_numfmt_code,
)
from .base import Check

_PASS_HALIGN = frozenset({"", "general", "right", "fill", "centercontinuous"})

_RE_INDEX_HEADER = re.compile(
        r"^(?:\[#\]|#|no\.?|num\.?|number|id|seq\.?|sequence|row|step|tab|idx|index"
        r"|case|scenario|check\s*#?|period|per\.?|payment\s*#?|pmt\s*#?"
        r"|month|mo\.?|week|wk\.?|day|year|yr\.?|quarter|qtr\.?|t|n|k|i)$",
        re.I,
)
_RE_BRACKET_UNIT_SUBHDR = re.compile(r"^\[[^\]]{1,12}\]$")
_RE_INDEX_SUBSTR = re.compile(
        r"\b(?:period\s*#|payment\s*#|pmt\s*#|check\s*#|row\s*#|tab\s*#"
        r"|scenario\s*#|case\s*#|step\s*#|month\s*#|year\s*#|seq\b|index\b)\b",
        re.I,
)
_RE_FLAG_HEADER = re.compile(
        r"\b(?:flag|active|switch|sign|include|enabled|indicator|binary"
        r"|1/0|0/1|trigger|mask|eligible|in\s+period)\b",
        re.I,
)

_HEADER_LOOKAHEAD_ROWS = 15


def _monotonic_index_positions(pairs: list[tuple[int, int]]) -> set[int]:
    """Positions (rows or cols) in a centered consecutive +1 integer run."""
    if len(pairs) < 3:
        return set()
    ordered = sorted(pairs, key=lambda x: x[0])
    exempt: set[int] = set()
    run_start = 0
    for i in range(1, len(ordered) + 1):
        is_cont = (
                i < len(ordered)
                and ordered[i][1] == ordered[i - 1][1] + 1
                and ordered[i][0] - ordered[i - 1][0] <= 2
        )
        if not is_cont:
            run = ordered[run_start:i]
            if len(run) >= 3 and (0 <= run[0][1] <= 100 or 1900 <= run[0][1] <= 2100):
                for pos, _v in run:
                    exempt.add(pos)
            run_start = i
    return exempt


def _nearest_header_text(
        header_rows: list[int],
        headers: list[tuple[int, str]],
        r: int,
        num_rows: list[int],
        max_distance: int = 6,
) -> str:
    """Nearest column header text strictly above row r within the same table.

  Matches when the header is within `max_distance` rows above `r`, or when
  `num_rows` runs contiguously from the header down to `r` without a blank gap
  of 2+ rows (so a header in an upper table never leaks across blank spacers
  into an unrelated lower table).
  """
    if not header_rows:
        return ""
    idx = bisect_left(header_rows, r) - 1
    if idx < 0:
        return ""
    hr, txt = headers[idx]
    if r - hr > max_distance:
        # Check whether num_rows bridges hr..r contiguously without a >=2-row blank gap.
        pos = bisect_left(num_rows, hr + 1)
        prev_r = hr
        contiguous = True
        while pos < len(num_rows) and num_rows[pos] <= r:
            cur_r = num_rows[pos]
            if cur_r - prev_r > 2:
                contiguous = False
                break
            prev_r = cur_r
            pos += 1
        if not contiguous or r - prev_r > 2:
            return ""
    # If the immediate sub-header is a bracketed unit like "[#]" or "[yrs]",
    # return "[#]" as-is (matches _RE_INDEX_HEADER) or step up one row to the
    # parent column header when present directly above.
    if (
            _RE_BRACKET_UNIT_SUBHDR.match(txt)
            and not _RE_INDEX_HEADER.match(txt)
            and idx > 0
            and headers[idx][0] - headers[idx - 1][0] <= 2
    ):
        return headers[idx - 1][1]
    return txt


class C64(Check):
    number = 64
    key = "Formatting/Numbers right-aligned"
    needs_cells = True
    needs_values = True
    sheet_kinds = ("worksheet", "dialogsheet", "macrosheet")

    def start(self, wb):
        super().start(wb)
        self.st = wb.styles
        self.date1904 = bool(wb.date1904)
        self._starting = load_starting_alignments(wb)
        self._n_sheets_checked = 0
        self._exempt_sheets: list[str] = []
        self._n_num_ok = 0
        self._n_num_exempt = 0
        self._n_failing_cells = 0
        self._style_cache: dict = {}

    def _style_info(self, s: int) -> tuple:
        info = self._style_cache.get(s)
        if info is None:
            halign = cell_halign(self.st, s)
            font = self.st.font(s)
            border = self.st.border(s)
            code = resolve_numfmt_code(self.st, s)
            try:
                pos_blank = N.render(1.0, code, date1904=self.date1904).is_blank
                neg_blank = N.render(-1.0, code, date1904=self.date1904).is_blank
                zero_blank = N.render(0.0, code, date1904=self.date1904).is_blank
            except GradingError:
                pos_blank = neg_blank = zero_blank = False
            info = (
                    halign,
                    bool(font.b),
                    has_nonwhite_fill(self.st, s),
                    bool(border.bottom.style),
                    bool(border.top.style),
                    is_date_format(code, self.date1904),
                    is_plain_integer_format(code, self.date1904),
                    pos_blank,
                    neg_blank,
                    zero_blank,
            )
            self._style_cache[s] = info
        return info

    def sheet_start(self, head):
        if is_exempt_sheet_name(head.name):
            self._exempt_sheets.append(head.name)
            return False
        self._col_num_rows: dict[int, list[int]] = defaultdict(list)
        self._col_headers: dict[int, list[tuple[int, str]]] = defaultdict(list)
        self._col_date_total: dict[int, int] = defaultdict(int)
        self._col_date_center: dict[int, int] = defaultdict(int)
        self._col_non_date_total: dict[int, int] = defaultdict(int)
        self._col_center_ints: dict[int, list[tuple[int, int]]] = defaultdict(list)
        self._row_center_ints: dict[int, list[tuple[int, int]]] = defaultdict(list)
        self._col_center_flags: dict[int, int] = defaultdict(int)
        self._top_texts: dict[tuple[int, int], str] = {}
        self._candidates: list[tuple] = []
        return None

    def _read_value(self, cell):
        if cell.is_formula_result:
            if not cell.value_trusted:
                self.note_default(
                        "untrusted_value",
                        f"{cell.sheet}!{cell.ref} (source={cell.value_source})",
                )
                return None
            return self.require_value(cell)
        return cell.value

    def cell(self, cell):
        if cell.is_blank:
            return
        v = self._read_value(cell)
        if v is None or isinstance(v, (bool, ExcelError)):
            return
        (
                halign,
                is_bold,
                has_fill,
                has_bot,
                has_top,
                code_is_date,
                plain_int,
                pos_blank,
                neg_blank,
                zero_blank,
        ) = self._style_info(cell.s)

        if isinstance(v, str) and cell.t != "d":
            text = v.strip()
            if not text:
                return
            if cell.row <= 10 and cell.col <= 6:
                self._top_texts[(cell.row, cell.col)] = text
            if len(text) <= 50:
                self._col_headers[cell.col].append((cell.row, text))
            return

        if cell.t == "d":
            is_date = True
            num_val = None
            is_plain_int = False
        elif isinstance(v, (int, float)):
            num_val = float(v)
            if (
                    (num_val > 0 and pos_blank)
                    or (num_val < 0 and neg_blank)
                    or (num_val == 0 and zero_blank)
            ):
                return
            is_date = code_is_date
            is_plain_int = (not is_date) and plain_int
        else:
            return

        self._col_num_rows[cell.col].append(cell.row)
        if is_date:
            self._col_date_total[cell.col] += 1
            if halign == "center":
                self._col_date_center[cell.col] += 1
        else:
            self._col_non_date_total[cell.col] += 1
            if (
                    halign == "center"
                    and is_plain_int
                    and num_val is not None
                    and num_val == int(num_val)
            ):
                iv = int(num_val)
                if 0 <= iv <= 5000:
                    self._col_center_ints[cell.col].append((cell.row, iv))
                    self._row_center_ints[cell.row].append((cell.col, iv))
                if iv in (-1, 0, 1):
                    self._col_center_flags[cell.col] += 1

        if halign in _PASS_HALIGN:
            self._n_num_ok += 1
            return

        self._candidates.append((
                cell.row,
                cell.col,
                halign,
                is_date,
                num_val,
                is_plain_int,
                is_bold,
                has_fill,
                has_bot,
                has_top,
        ))

    def sheet_end(self, head, tail):
        if not hasattr(self, "_candidates"):
            return
        if is_qa_sheet_by_role(head.name, self._top_texts):
            self._exempt_sheets.append(head.name)
            del self._candidates
            return
        self._n_sheets_checked += 1
        merges = [m for m in tail.merges if not m.is_single_cell]
        for rows in self._col_num_rows.values():
            rows.sort()
        sorted_headers: dict[int, list[tuple[int, str]]] = {}
        header_row_idx: dict[int, list[int]] = {}
        for c, hdrs in self._col_headers.items():
            hdrs.sort(key=lambda x: x[0])
            sorted_headers[c] = hdrs
            header_row_idx[c] = [hr for hr, _ in hdrs]
        starting_sheet = self._starting.get(head.name) or {}
        is_changelog = is_changelog_sheet(head.name)

        mono_rows: dict[int, set[int]] = {
                c: _monotonic_index_positions(pairs)
                for c, pairs in self._col_center_ints.items()
        }
        mono_cols: dict[int, set[int]] = {
                r: _monotonic_index_positions(pairs)
                for r, pairs in self._row_center_ints.items()
        }

        bad_by_align: dict[str, list[tuple[int, int]]] = defaultdict(list)
        bad_center: list[tuple[int, int]] = []

        for (
                r,
                c,
                halign,
                is_date,
                num_val,
                is_plain_int,
                is_bold,
                has_fill,
                has_bot,
                has_top,
        ) in self._candidates:
            if merges and hidden_by_merge(merges, r, c):
                continue
            if starting_sheet.get((r, c)) == halign:
                self._n_num_exempt += 1
                continue

            num_rows = self._col_num_rows.get(c, [])
            styled_header = is_bold or has_fill or has_bot or has_top
            has_num_below = has_row_in_range(
                    num_rows, r + 1, r + _HEADER_LOOKAHEAD_ROWS
            )
            prev_num = nearest_row_before(num_rows, r)

            if halign == "center":
                # Exemption 1: Period / calendar-year / date header rows above data.
                if has_num_below and (
                        prev_num is None or r - prev_num >= 2 or styled_header
                ):
                    if is_date and (styled_header or r <= 10):
                        self._n_num_exempt += 1
                        continue
                    if (
                            not is_date
                            and is_plain_int
                            and num_val is not None
                            and num_val == int(num_val)
                    ):
                        iv = int(num_val)
                        if (1900 <= iv <= 2100 and (styled_header or r <= 10)) or (
                                0 <= iv <= 100 and styled_header
                        ):
                            self._n_num_exempt += 1
                            continue

                # Exemption 2: Centered row-index / ID / sequence / period counters
                # (vertical down a column or horizontal across a header row).
                if (
                        not is_date
                        and is_plain_int
                        and num_val is not None
                        and num_val == int(num_val)
                        and 0 <= int(num_val) <= 5000
                ):
                    if r in mono_rows.get(c, ()) or c in mono_cols.get(r, ()):
                        self._n_num_exempt += 1
                        continue
                    hdr = _nearest_header_text(
                            header_row_idx.get(c, []), sorted_headers.get(c, []), r, num_rows
                    )
                    if hdr and (
                            _RE_INDEX_HEADER.match(hdr) or _RE_INDEX_SUBSTR.search(hdr)
                    ):
                        self._n_num_exempt += 1
                        continue

                # Exemption 3: Centered binary/ternary indicator flags (0/1, +1/-1).
                if (
                        not is_date
                        and is_plain_int
                        and num_val is not None
                        and num_val in (-1.0, 0.0, 1.0)
                ):
                    hdr = _nearest_header_text(
                            header_row_idx.get(c, []), sorted_headers.get(c, []), r, num_rows
                    )
                    if (hdr and _RE_FLAG_HEADER.search(hdr)) or (
                            self._col_center_flags.get(c, 0) >= 2
                    ):
                        self._n_num_exempt += 1
                        continue

                # Exemption 4: Uniformly centered dedicated date column.
                if is_date and (
                        is_changelog
                        or (
                                self._col_date_total.get(c, 0) >= 2
                                and self._col_non_date_total.get(c, 0) == 0
                                and self._col_date_center.get(c, 0)
                                == self._col_date_total.get(c, 0)
                        )
                ):
                    self._n_num_exempt += 1
                    continue

                bad_center.append((r, c))
            else:
                # Left / justify / distributed on numeric cells.
                # Metadata dates on Change Log / Version History are exempt.
                if is_date and is_changelog:
                    self._n_num_exempt += 1
                    continue
                bad_by_align[halign or "left"].append((r, c))

        for align_name, cells in sorted(bad_by_align.items()):
            self._n_failing_cells += len(cells)
            self.add_cell_mistakes(
                    head.name,
                    cells,
                    f"Numeric cell(s) {{range}} ({{n}} cell(s)) explicitly"
                    f" {align_name}-aligned; numbers should be right-aligned.",
            )
        if bad_center:
            self._n_failing_cells += len(bad_center)
            self.add_cell_mistakes(
                    head.name,
                    bad_center,
                    "Numeric cell(s) {range} ({n} cell(s)) explicitly center-aligned;"
                    " financial and calculation numbers should be right-aligned.",
            )
        del self._candidates

    def finish(self) -> dict:
        stats = {
                "n_sheets_checked": self._n_sheets_checked,
                "exempt_sheets": self._exempt_sheets,
                "n_num_ok": self._n_num_ok,
                "n_num_exempt": self._n_num_exempt,
                "n_failing_cells": self._n_failing_cells,
        }
        return self.verdict(
                f"All numeric cells are right-aligned across {self._n_sheets_checked}"
                " checked sheet(s).",
                f"{self._n_failing_cells} numeric cell(s) in {{n}} range(s) are"
                " explicitly left- or center-aligned.",
                stats,
        )
