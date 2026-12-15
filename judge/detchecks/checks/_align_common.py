"""Shared helpers for alignment deterministic checks (#63 and #64)."""

from __future__ import annotations

from bisect import bisect_left, bisect_right
import os
import re
from typing import Optional

from ..core import numfmt as N
from ..core.package import Package
from ..core.sheet import SheetContext, SheetStream
from ..core.styles import is_unknown
from ..errors import GradingError
from .c74 import is_instructions_sheet

_QA_EXACT_NAMES = frozenset({
        "answers",
        "q&a",
        "qa",
        "q & a",
        "q_and_a",
        "questions & answers",
        "questions and answers",
})

_NON_QA_AGENT_SHEETS = frozenset({
        "answer map",
        "answer build",
        "answer workings",
        "summary",
        "executive summary",
        "cover",
        "contents",
        "toc",
        "table of contents",
        "checks",
        "error checks",
        "assumptions",
        "assumption",
        "inputs",
        "change log",
        "changelog",
        "version history",
        "glossary",
        "legend",
        "dashboard",
        "outputs",
        "valuation",
})

_META_EXACT_NAMES = frozenset({
        "cover",
        "cover sheet",
        "checks",
        "check",
        "error checks",
        "error check",
        "legend",
        "glossary",
        "contents",
        "toc",
        "table of contents",
        "index",
        "change log",
        "changelog",
        "version history",
        "control",
        "controls",
        "readme",
        "about",
        "overview",
        "notes",
        "title",
        "how to use",
        "how to use this model",
})

_RE_META_WORD = re.compile(
        r"\b(?:cover|checks?|legend|glossary|contents|toc|changelog|change log|"
        r"version history|readme)\b",
        re.I,
)

_RE_CHANGELOG_WORD = re.compile(
        r"\b(?:change log|changelog|version history|revision history|revisions?)\b",
        re.I,
)

_RE_QUESTION_HDR = re.compile(r"\bquestions?\b|\bq\s*#|\bq\.(?=\s|$)", re.I)
_RE_ANSWER_HDR = re.compile(r"\b(?:answer|answers|response|responses)\b", re.I)


def is_qa_sheet_name(name: str) -> bool:
    low = (name or "").strip().casefold()
    return low.startswith("questions") or low in _QA_EXACT_NAMES


def is_exempt_sheet_name(name: str) -> bool:
    return is_instructions_sheet(name) or is_qa_sheet_name(name)


def is_qa_sheet_by_role(
        name: str, top_texts: dict[tuple[int, int], str]
) -> bool:
    """Role-based Q&A sheet detector (rows 1..10, cols 1..6).

  Requires two distinct short column-header cells (<= 32 chars) on the same row
  — one matching Question and another matching Answer — so a single prose
  subtitle mentioning 'answers on Questions' never triggers a false match.
  """
    if is_qa_sheet_name(name):
        return True
    low = re.sub(r"[_\-\s]+", " ", (name or "").strip().casefold())
    if low in _NON_QA_AGENT_SHEETS:
        return False
    by_row: dict[int, list[tuple[int, str]]] = {}
    for (r, c), txt in top_texts.items():
        if 1 <= r <= 10 and 1 <= c <= 6:
            t = txt.strip()
            if len(t) <= 32:
                by_row.setdefault(r, []).append((c, t))
    for cells in by_row.values():
        q_cols = {c for c, t in cells if _RE_QUESTION_HDR.search(t)}
        a_cols = {c for c, t in cells if _RE_ANSWER_HDR.search(t)}
        if q_cols and a_cols and (len(q_cols | a_cols) >= 2):
            return True
    return False


def is_meta_or_legend_sheet(name: str) -> bool:
    norm = re.sub(r"[_\-\s]+", " ", (name or "").strip().casefold())
    return norm in _META_EXACT_NAMES or bool(_RE_META_WORD.search(norm))


def is_changelog_sheet(name: str) -> bool:
    norm = re.sub(r"[_\-\s]+", " ", (name or "").strip().casefold())
    return bool(_RE_CHANGELOG_WORD.search(norm))


def hidden_by_merge(merges: list, r: int, c: int) -> bool:
    """True when (r, c) is a non-anchor covered cell of a multi-cell merge."""
    for m in merges:
        if m.r1 <= r <= m.r2 and m.c1 <= c <= m.c2 and (r, c) != (m.r1, m.c1):
            return True
    return False


def cell_halign(st, s: Optional[int]) -> str:
    return (st.xf(s).alignment.horizontal or "").strip().lower()


def has_nonwhite_fill(st, s: Optional[int]) -> bool:
    fc = st.fill_color(s)
    if fc is None:
        return False
    if is_unknown(fc):
        return True
    return str(fc).upper() != "FFFFFFFF"


def resolve_numfmt_code(st, s: Optional[int]) -> str:
    try:
        return N.resolve_format(st.num_fmt_id(s), st.num_fmts)
    except GradingError:
        return "General"


def is_date_format(code: str, date1904: bool = False) -> bool:
    try:
        return N.render(45000.0, code, date1904=date1904).kind in (
                "date",
                "elapsed",
        )
    except GradingError:
        return False


def is_plain_integer_format(code: str, date1904: bool = False) -> bool:
    """True for General / plain integer formats without currency, %, decimals."""
    c = (code or "").strip()
    if not c or c.lower() == "general" or c == "@":
        return True
    try:
        r = N.render(42.0, c, date1904=date1904)
    except GradingError:
        return False
    if r.kind not in ("general", "number"):
        return False
    txt = r.text.strip()
    return txt.isdigit() and int(txt) == 42


def has_row_in_range(sorted_rows: list[int], lo: int, hi: int) -> bool:
    """True if sorted_rows has any value r with lo <= r <= hi."""
    if not sorted_rows:
        return False
    idx = bisect_left(sorted_rows, lo)
    return idx < len(sorted_rows) and sorted_rows[idx] <= hi


def nearest_row_before(sorted_rows: list[int], r: int) -> Optional[int]:
    """Largest value strictly < r in sorted_rows, or None."""
    if not sorted_rows:
        return None
    idx = bisect_left(sorted_rows, r)
    return sorted_rows[idx - 1] if idx > 0 else None


def nearest_row_after(sorted_rows: list[int], r: int) -> Optional[int]:
    """Smallest value strictly > r in sorted_rows, or None."""
    if not sorted_rows:
        return None
    idx = bisect_right(sorted_rows, r)
    return sorted_rows[idx] if idx < len(sorted_rows) else None


def load_starting_alignments(wb) -> dict[str, dict[tuple[int, int], str]]:
    """Returns {sheet_name: {(row, col): halign}} for the starting workbook.

  Cached on `wb` so C63 and C64 share one lightweight scan. Returns {} when no
  starting workbook path is supplied in task_meta or the file cannot be read.
  """
    cached = getattr(wb, "_starting_halign_cache", None)
    if cached is not None:
        return cached
    out: dict[str, dict[tuple[int, int], str]] = {}
    path = (getattr(wb, "task_meta", None) or {}).get("starting_workbook_path")
    if not path or not isinstance(path, str) or not os.path.isfile(path):
        wb._starting_halign_cache = out
        return out
    pkg = None
    try:
        pkg = Package.open(path)
        if not pkg.is_spreadsheetml:
            wb._starting_halign_cache = out
            return out
        st = pkg.styles
        for info in pkg.sheets:
            if info.kind not in ("worksheet", "dialogsheet", "macrosheet"):
                continue
            if not info.part:
                continue
            sheet_map: dict[tuple[int, int], str] = {}
            ctx = SheetContext(info.name, pkg)
            with SheetStream(pkg, info) as stream:
                stream.read_head()
                stream.read_body(
                        None,
                        lambda cell, m=sheet_map: (
                                None
                                if cell.is_blank
                                else m.__setitem__(
                                        (cell.row, cell.col), cell_halign(st, cell.s)
                                )
                        ),
                        ctx,
                )
            out[info.name] = sheet_map
    except Exception:  # noqa: BLE001
        out = {}
    finally:
        if pkg is not None:
            try:
                pkg.close()
            except Exception:  # noqa: BLE001
                pass
    wb._starting_halign_cache = out
    return out
