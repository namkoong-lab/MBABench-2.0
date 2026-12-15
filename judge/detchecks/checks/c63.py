"""63 Formatting/Text left-aligned.

Rule (rubric_9 #63): Populated body text cells and row labels must be
left-aligned (Excel's default General alignment renders text left-aligned and
passes).

Exemptions:
  1. Instructions sheet and Questions/Q&A sheet (detected by name or role).
  2. Inherited starting-workbook cells whose alignment is unchanged.
  3. Default/General, left, justify, distributed, fill, and centerContinuous
     (Center Across Selection banners mandated by #74).
  4. Column headers above numeric/date columns (including multi-row header
     bands and styled table/section header bars).
  5. Short centered status/check/flag badges (<= 12 chars: OK, PASS, FAIL,
     YES, NO, ON, OFF, ACTIVE, N/A, etc.) and centered legend color swatches
     on Cover/Checks/Legend/Glossary/Contents tabs.
  6. Short centered unit/currency/symbol/case-selector tags ([$], [%], [#],
     USD, Base, Upside, Downside, etc.) and centered sheet title/subtitle
     banners in top rows.
"""

from __future__ import annotations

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
        is_exempt_sheet_name,
        is_meta_or_legend_sheet,
        is_qa_sheet_by_role,
        load_starting_alignments,
        nearest_row_before,
        resolve_numfmt_code,
)
from .base import Check

_PASS_HALIGN = frozenset({
        "",
        "general",
        "left",
        "justify",
        "distributed",
        "fill",
        "centercontinuous",
})

_STATUS_BADGES = frozenset({
        "ok",
        "pass",
        "passed",
        "fail",
        "failed",
        "error",
        "err",
        "warn",
        "warning",
        "alert",
        "check",
        "yes",
        "no",
        "y",
        "n",
        "on",
        "off",
        "true",
        "false",
        "active",
        "inactive",
        "open",
        "closed",
        "n/a",
        "na",
        "n.a.",
        "tbd",
        "none",
        "null",
        "match",
        "matched",
        "mismatch",
        "valid",
        "invalid",
        "enabled",
        "disabled",
        "-",
        "\u2014",
        "\u2013",
        "--",
        "\u2713",
        "\u2717",
        "\u2714",
        "\u2718",
        "x",
})

_STATUS_PREFIXES = ("pass", "fail", "ok ", "ok:", "warn", "check ")

_UNIT_AND_CASE_TAGS = frozenset({
        "$",
        "\u20ac",
        "\u00a3",
        "\u00a5",
        "%",
        "x",
        "bps",
        "bp",
        "usd",
        "eur",
        "gbp",
        "jpy",
        "chf",
        "cad",
        "aud",
        "sgd",
        "hkd",
        "cny",
        "days",
        "day",
        "yrs",
        "yr",
        "years",
        "year",
        "mos",
        "mo",
        "months",
        "month",
        "wks",
        "wk",
        "qtrs",
        "qtr",
        "hrs",
        "hr",
        "units",
        "unit",
        "shares",
        "sh",
        "k",
        "m",
        "mm",
        "bn",
        "b",
        "$k",
        "$m",
        "$mm",
        "$bn",
        "$000",
        "$000s",
        "000s",
        "pct",
        "ratio",
        "count",
        "idx",
        "index",
        "date",
        "flag",
        "bool",
        "text",
        "str",
        "num",
        "base",
        "upside",
        "downside",
        "bull",
        "bear",
        "low",
        "mid",
        "high",
        "best",
        "worst",
        "actual",
        "forecast",
        "budget",
        "plan",
        "a",
        "e",
        "f",
        "p",
        "act",
        "est",
        "proj",
        "fcst",
        "case 1",
        "case 2",
        "case 3",
        "base case",
        "s1",
        "s2",
        "s3",
})

_RE_BRACKET_UNIT = re.compile(r"^\[[^\]]{1,10}\]$")
_RE_PERIOD_LABEL = re.compile(
        r"^(?:FY|CY|Q[1-4]|H[12]|P|M|W|Y|T|Yr)\s*[-/+]?\s*\d{1,4}[AEFP]?$",
        re.I,
)
_RE_INDEX_SYM = re.compile(r"^[#\-/|+*=<>~?]$")

_DATA_TYPE_FLAGS = frozenset({
        "a",
        "e",
        "f",
        "p",
        "act",
        "est",
        "proj",
        "fcst",
        "actual",
        "estimate",
        "forecast",
        "projected",
        "proxy",
        "hist",
        "historical",
        "budget",
        "plan",
        "ltm",
        "ntm",
})

_RE_NUMERIC_STRING = re.compile(
        r"^\(?[\s$€£¥+\-]*\d{1,3}(?:,\d{3})*(?:\.\d+)?(?:[eE][+-]?\d+)?\s*[%xX]?\)?$"
        r"|^\(?[\s$€£¥+\-]*\d+(?:\.\d+)?(?:[eE][+-]?\d+)?\s*[%xX]?\)?$"
)
_RE_DATE_STRING = re.compile(
        r"^(?:\d{4}[-/]\d{1,2}[-/]\d{1,2}"
        r"|\d{1,2}[-/]\d{1,2}[-/]\d{2,4}"
        r"|\d{1,2}[-\s](?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[-\s]\d{2,4}"
        r"|(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[-\s]\d{2,4})$",
        re.I,
)


def _is_numeric_or_date_string(text: str) -> bool:
    return bool(_RE_NUMERIC_STRING.match(text) or _RE_DATE_STRING.match(text))


_LEGEND_SWATCH_TOKENS = frozenset({
        "input",
        "inputs",
        "hardcoded",
        "hardcoded input",
        "assumption",
        "assumptions",
        "driver",
        "formula",
        "formulas",
        "calculation",
        "calculations",
        "same-sheet",
        "link",
        "links",
        "cross-sheet",
        "cross-sheet link",
        "ext. link",
        "ext link",
        "external",
        "external link",
        "external links",
        "header",
        "total",
        "subtotal",
        "output",
        "outputs",
        "check",
        "checks",
        "warning",
        "error",
        "override",
        "exception",
        "note",
        "notes",
        "hyperlink",
        "zero",
        "zeros",
        "negative",
        "negatives",
        "positive",
        "yellow",
        "blue",
        "black",
        "green",
        "red",
        "gray",
        "grey",
        "wip",
        "tbd",
})

_HEADER_LOOKAHEAD_ROWS = 15
_RE_SHORT_CODE_COL_HEADER = re.compile(
        r"\b(?:unit|units|currency|ccy|code|ticker|symbol|id|flag|status|type|"
        r"grade|rating|class|tier|case|scenario|check|ref|tag)\b",
        re.I,
)


def _is_centered_status_or_tag(
        text: str,
        is_meta_sheet: bool,
        has_fill: bool,
        has_bot: bool,
        has_top: bool,
) -> bool:
    low = text.casefold()
    n = len(text)
    if n <= 12 and low in _STATUS_BADGES:
        return True
    if n <= 16 and any(low.startswith(p) for p in _STATUS_PREFIXES):
        return True
    if n <= 10:
        if (
                low in _UNIT_AND_CASE_TAGS
                or _RE_BRACKET_UNIT.match(text)
                or _RE_PERIOD_LABEL.match(text)
                or n == 1
                or _RE_INDEX_SYM.match(text)
        ):
            return True
    if (
            is_meta_sheet
            and n <= 20
            and (has_fill or has_bot or has_top or low in _LEGEND_SWATCH_TOKENS)
    ):
        return True
    return False


class C63(Check):
    number = 63
    key = "Formatting/Text left-aligned"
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
        self._n_text_ok = 0
        self._n_text_exempt = 0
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
                text_blank = N.render("x", code, date1904=self.date1904).is_blank
                pos_blank = N.render(1.0, code, date1904=self.date1904).is_blank
                zero_blank = N.render(0.0, code, date1904=self.date1904).is_blank
            except GradingError:
                text_blank = pos_blank = zero_blank = False
            info = (
                    halign,
                    bool(font.b),
                    float(font.sz) if font.sz is not None else 11.0,
                    has_nonwhite_fill(self.st, s),
                    bool(border.bottom.style),
                    bool(border.top.style),
                    text_blank,
                    pos_blank,
                    zero_blank,
            )
            self._style_cache[s] = info
        return info

    def sheet_start(self, head):
        if is_exempt_sheet_name(head.name):
            self._exempt_sheets.append(head.name)
            return False
        self._col_num_rows: dict[int, list[int]] = defaultdict(list)
        self._col_year_rows: dict[int, set[int]] = defaultdict(set)
        self._col_text_count: dict[int, int] = defaultdict(int)
        self._col_max_text_len: dict[int, int] = defaultdict(int)
        self._col_short_center_count: dict[int, int] = defaultdict(int)
        self._col_headers: dict[int, list[tuple[int, str]]] = defaultdict(list)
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
                font_sz,
                has_fill,
                has_bot,
                has_top,
                text_blank,
                pos_blank,
                zero_blank,
        ) = self._style_info(cell.s)
        if cell.t == "d":
            self._col_num_rows[cell.col].append(cell.row)
            return
        if isinstance(v, (int, float)):
            if (v == 0 and zero_blank) or (v != 0 and pos_blank):
                return
            self._col_num_rows[cell.col].append(cell.row)
            if float(v) == int(v) and 1900 <= int(v) <= 2100:
                self._col_year_rows[cell.col].add(cell.row)
            return
        if not isinstance(v, str):
            return
        text = v.strip()
        if not text or text_blank:
            return
        self._col_text_count[cell.col] += 1
        if len(text) > self._col_max_text_len[cell.col]:
            self._col_max_text_len[cell.col] = len(text)
        if cell.row <= 10 and cell.col <= 6:
            self._top_texts[(cell.row, cell.col)] = text
        if len(text) <= 40 and (is_bold or has_fill or has_bot or has_top or cell.row <= 10):
            self._col_headers[cell.col].append((cell.row, text))
        if halign in _PASS_HALIGN:
            self._n_text_ok += 1
            return
        if halign == "center" and len(text) <= 8:
            self._col_short_center_count[cell.col] += 1
        self._candidates.append((
                cell.row,
                cell.col,
                halign,
                text,
                is_bold,
                font_sz,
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
        starting_sheet = self._starting.get(head.name) or {}
        is_meta = is_meta_or_legend_sheet(head.name)

        # Track rows that contain multiple text candidates sitting above numeric
        # columns (multi-column header bands).
        row_hdr_cols: dict[int, int] = defaultdict(int)
        for r, c, _ha, _txt, _b, _sz, _f, _bot, _top in self._candidates:
            if has_row_in_range(
                    self._col_num_rows.get(c, []), r + 1, r + _HEADER_LOOKAHEAD_ROWS
            ):
                row_hdr_cols[r] += 1

        bad_right: list[tuple[int, int]] = []
        bad_center: list[tuple[int, int]] = []
        sample_texts: dict[str, list[str]] = {"right": [], "center": []}

        for (
                r,
                c,
                halign,
                text,
                is_bold,
                font_sz,
                has_fill,
                has_bot,
                has_top,
        ) in self._candidates:
            if merges and hidden_by_merge(merges, r, c):
                continue
            if starting_sheet.get((r, c)) == halign:
                self._n_text_exempt += 1
                continue

            # Exemption 1: Column header above numeric/date column (including
            # multi-row header bands beneath year rows, data-type designation rows
            # like A/E/F/P, unbolded centered sub-headers directly above numbers, and
            # sibling columns in a multi-column table header row).
            num_rows = self._col_num_rows.get(c, [])
            has_num_below = has_row_in_range(
                    num_rows, r + 1, r + _HEADER_LOOKAHEAD_ROWS
            )
            prev_num = nearest_row_before(num_rows, r)
            prev_is_year_hdr = (
                    prev_num is not None
                    and prev_num in self._col_year_rows.get(c, ())
                    and r - prev_num <= 2
            )
            styled_header = is_bold or has_fill or has_bot or has_top
            if text.casefold() in _DATA_TYPE_FLAGS and (
                    prev_is_year_hdr or row_hdr_cols[r] >= 2 or has_num_below
            ):
                self._n_text_exempt += 1
                continue
            if has_num_below:
                if styled_header and (
                        prev_num is None
                        or r - prev_num >= 2
                        or prev_is_year_hdr
                        or has_fill
                        or has_bot
                ):
                    self._n_text_exempt += 1
                    continue
                if (prev_num is None or r - prev_num >= 2 or prev_is_year_hdr) and (
                        row_hdr_cols[r] >= 2 or r <= 5
                ):
                    self._n_text_exempt += 1
                    continue
                # Unbolded centered column sub-header directly above a numeric/year row
                # (e.g., "Perpetuity" directly beneath "Stage 2 TV" and above 2036).
                if (
                        halign == "center"
                        and prev_num is None
                        and len(text) <= 24
                        and has_row_in_range(num_rows, r + 1, r + 2)
                ):
                    self._n_text_exempt += 1
                    continue
            elif (row_hdr_cols[r] >= 2 or row_hdr_cols.get(r + 1, 0) >= 2) and (
                    styled_header or _RE_PERIOD_LABEL.match(text) or len(text) <= 16
            ):
                self._n_text_exempt += 1
                continue

            # Numeric or date-formatted strings (e.g., '02/28/2026', '1,234.56',
            # '1'..'3') follow numeric/date conventions when right-aligned or when
            # centered on meta/legend tabs or as small integer/date tags.
            if _is_numeric_or_date_string(text):
                if halign == "right":
                    self._n_text_exempt += 1
                    continue
                if halign == "center" and (
                        is_meta
                        or _RE_DATE_STRING.match(text)
                        or (text.isdigit() and len(text) <= 3)
                ):
                    self._n_text_exempt += 1
                    continue

            if halign == "center":
                # Exemptions 2-4: status/check badges, legend swatches, unit/case tags.
                if _is_centered_status_or_tag(
                        text, is_meta, has_fill, has_bot, has_top
                ):
                    self._n_text_exempt += 1
                    continue
                # Dedicated narrow symbol/unit/code column ONLY when headed by a
                # matching unit/code/ticker/status/symbol header (never plain row labels).
                if (
                        len(text) <= 8
                        and self._col_short_center_count.get(c, 0) >= 3
                        and self._col_max_text_len.get(c, 0) <= 14
                ):
                    col_hdrs = self._col_headers.get(c, ())
                    has_code_hdr = any(
                            0 < r - hr <= _HEADER_LOOKAHEAD_ROWS
                            and _RE_SHORT_CODE_COL_HEADER.search(htxt)
                            for hr, htxt in col_hdrs
                    )
                    if has_code_hdr:
                        self._n_text_exempt += 1
                        continue
                # Exemption 5: Top-of-sheet title/subtitle banner.
                if r <= 4 and (is_bold or font_sz >= 12.0 or has_fill):
                    self._n_text_exempt += 1
                    continue
                # Exemption 6: Shaded section/table header bar.
                if has_fill and (is_bold or font_sz >= 11.5) and len(text) <= 60:
                    self._n_text_exempt += 1
                    continue
                bad_center.append((r, c))
                if len(sample_texts["center"]) < 3:
                    sample_texts["center"].append(text[:30])
            else:
                # Short right-aligned parameter/tag value sitting inside a predominantly
                # numeric key-value column (e.g. "Monthly", "Act/Act", "Base" in an
                # Assumptions/Summary value column).
                n_nums = len(num_rows)
                n_txts = self._col_text_count.get(c, 0)
                if len(text) <= 14 and n_nums >= 3 and n_nums > n_txts:
                    self._n_text_exempt += 1
                    continue
                bad_right.append((r, c))
                if len(sample_texts["right"]) < 3:
                    sample_texts["right"].append(text[:30])

        if bad_right:
            self._n_failing_cells += len(bad_right)
            ex = ", ".join(repr(s) for s in sample_texts["right"])
            self.add_cell_mistakes(
                    head.name,
                    bad_right,
                    "Text cell(s) {range} ({n} cell(s)) explicitly right-aligned"
                    f" (e.g., {ex}); body text and row labels should be left-aligned.",
            )
        if bad_center:
            self._n_failing_cells += len(bad_center)
            ex = ", ".join(repr(s) for s in sample_texts["center"])
            self.add_cell_mistakes(
                    head.name,
                    bad_center,
                    "Text cell(s) {range} ({n} cell(s)) explicitly center-aligned"
                    f" (e.g., {ex}); body text and row labels should be left-aligned.",
            )
        del self._candidates

    def finish(self) -> dict:
        stats = {
                "n_sheets_checked": self._n_sheets_checked,
                "exempt_sheets": self._exempt_sheets,
                "n_text_ok": self._n_text_ok,
                "n_text_exempt": self._n_text_exempt,
                "n_failing_cells": self._n_failing_cells,
        }
        return self.verdict(
                f"All body text cells are left-aligned across {self._n_sheets_checked}"
                " checked sheet(s).",
                f"{self._n_failing_cells} body text cell(s) in {{n}} range(s) are"
                " explicitly right- or center-aligned.",
                stats,
        )
