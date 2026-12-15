"""Unit tests for calibration autorater fixes, C63/C64/C122, and rubric guidance.

    cd judge && python3 -m detchecks.tests.test_calibration_fixes

Plain asserts; also collectable by pytest.
"""
from __future__ import annotations

import datetime
import json
import os
import pathlib
import sys
import tempfile
import traceback
import types
from unittest import mock

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

from detchecks import api as det_api
from detchecks import checks as det_checks_pkg
from detchecks.checks import _align_common
from utils import det_checks, excel_utils, rubric_guidance, workbook_properties

_JUDGE_ROOT = pathlib.Path(__file__).resolve().parents[2]
_RUBRIC_PATH = _JUDGE_ROOT / "prompts" / "rubrics" / "rubric_9.json"
_WEIGHTS_PATH = _JUDGE_ROOT / "prompts" / "rubrics" / "rubric_9_weights.json"


def _save(wb: openpyxl.Workbook, tmpdir: str, name: str) -> str:
    path = pathlib.Path(tmpdir) / name
    wb.save(path)
    return str(path)


def test_date_zero_and_formula_string_zero_time_rendering():
    assert excel_utils._render_date_format(datetime.time(0, 0), r'd\-mmm\-yy;;\-') == "-"
    assert excel_utils._render_date_format(datetime.time(0, 0), 'dd-mmm-yyyy;;"-"') == "-"
    assert excel_utils._render_date_format(datetime.time(0, 0), "hh:mm:ss") == "00:00:00"

    f_cell = types.SimpleNamespace(
        value="=C10*EDATE($J$6,D10)",
        data_type="f",
        number_format='dd-mmm-yyyy;;"-"',
    )
    val_cell = types.SimpleNamespace(
        value="00:00:00",
        data_type="s",
        number_format='dd-mmm-yyyy;;"-"',
    )
    assert excel_utils._get_formatted_value(f_cell, val_cell) == "-"

    literal_cell = types.SimpleNamespace(
        value="00:00:00",
        data_type="s",
        number_format='dd-mmm-yyyy;;"-"',
    )
    assert "00:00:00" in excel_utils._get_formatted_value(literal_cell, val_cell)

    time_cell = types.SimpleNamespace(
        value="=A1",
        data_type="f",
        number_format="hh:mm:ss",
    )
    time_val = types.SimpleNamespace(
        value="00:00:00",
        data_type="s",
        number_format="hh:mm:ss",
    )
    assert "00:00:00" in excel_utils._get_formatted_value(time_cell, time_val)


def test_currency_locale_brackets_and_scientific_notation():
    for code, prefix in (
        ("[$USD-409]", "USD"),
        ("[$SGD-409]", "SGD"),
        ("[$CHF-409]", "CHF"),
        ("[$EUR-409]", "EUR"),
    ):
        fmt = f'{code}#,##0.00;({code}#,##0.00);"-"'
        assert not excel_utils._is_date_or_time_format(fmt), f"misclassified {fmt}"
        assert excel_utils._render_number_format(1234.5, fmt) == f"{prefix}1,234.50"
        assert excel_utils._render_number_format(0.0, fmt) == "-"

    assert excel_utils._render_number_format(1.23e-6, "0.00E+00") == "1.23E-06"
    assert excel_utils._render_number_format(0.0, "0.0E+00") == "0.0E+00"
    assert excel_utils._render_number_format(0.0, '0.0E+00;;"-"') == "-"
    assert excel_utils._render_number_format(0.0, "0.0E+00;-0.0E+00;0.0E+00") == "0.0E+00"


def test_judge_do_rounding_false_no_unbound_local_error():
    cell = types.SimpleNamespace(value=123.456789, data_type="n", number_format="General")
    with mock.patch.dict(os.environ, {"MBABENCHJUDGE_JUDGE_DO_ROUNDING": "false"}):
        out = excel_utils._get_formatted_value(cell, cell, _cached_config=None)
    assert out == "123.456789", f"unexpected output: {out!r}"


def test_empty_styled_cells_omit_font_and_alignment_tokens():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = None
    ws["A1"].font = Font(name="Aptos Narrow", size=11)
    ws["A1"].alignment = Alignment(horizontal="center")
    ws["A1"].fill = PatternFill("solid", fgColor="D9E1F2")
    full, _ = excel_utils.create_enhanced_cell_variants(ws["A1"], ws["A1"], row_idx=1, col_idx=1)
    assert "bgcolor:" in full
    assert "font:" not in full
    assert "halign:" not in full


def test_workbook_properties_hyperlinks_wrap_formula_load_rounding_and_tab_order():
    assert workbook_properties.SCHEMA_VERSION == 7
    assert workbook_properties._extract_formula_hyperlink(
        '=IFERROR(HYPERLINK("#Summary!A1","Go Summary"),"")'
    ) == ("#Summary!A1", "Go Summary")
    assert workbook_properties._extract_formula_hyperlink(
        '=IFNA(HYPERLINK("#Checks!B2","Checks"),"N/A")'
    ) == ("#Checks!B2", "Checks")

    with tempfile.TemporaryDirectory() as tmpdir:
        wb = openpyxl.Workbook()
        ws_cov = wb.active
        ws_cov.title = "Cover"
        ws_cov["A1"] = "Model Overview — final answers rounded to $0.01"
        ws_cov["A1"].alignment = Alignment(wrap_text=True)
        ws_cov.row_dimensions[1].height = 36
        ws_cov["A2"] = '=HYPERLINK("#Assumptions!A1","Go to Assumptions")'
        ws_cov["A3"] = '=IFERROR(HYPERLINK("#Outputs!A1","Go Outputs"),"")'

        ws_chk = wb.create_sheet("Checks")
        ws_chk["A1"] = "OK"

        ws_assump = wb.create_sheet("Assumptions")
        ws_assump["A1"] = 100
        ws_assump["A2"] = '=INDIRECT("A1")'
        ws_assump["A3"] = '="TODAY() in literal text is not volatile"'

        ws_out = wb.create_sheet("Outputs")
        ws_out["A1"] = "=ROUND(Assumptions!A1, 2)"

        attempt_path = pathlib.Path(tmpdir) / "ai_attempt.xlsx"
        wb.save(attempt_path)
        (pathlib.Path(tmpdir) / "det_checks.json").write_text(
            json.dumps({"values": {"timings": {"libreoffice_s": 2.45}}}),
            encoding="utf-8",
        )

        props = workbook_properties.extract_workbook_properties(wb, attempt_path)
        text = workbook_properties.render_properties_text(props)

        assert props["schema"] == 7
        assert props["workbook"]["total_formulas"] == 5
        assert props["workbook"]["total_volatile_formulas"] == 1
        assert props["workbook"]["libreoffice_recalc_s"] == 2.45
        assert "formula load: 5 total formulas (1 volatile, LibreOffice headless recalc 2.45s" in text
        assert "tab_order: 1:Cover -> 2:Checks -> 3:Assumptions -> 4:Outputs [NOTE: Checks tab precedes Assumptions/Calculations]" in text
        assert "[HYPERLINK formula]" in text
        assert "#Outputs!A1" in text
        assert "1=36.0(wrap)" in text or "1=36(wrap)" in text
        assert "workbook ROUND formulas on other sheets: Outputs=1" in text

        # Clean tab order omits misplaced-Checks note.
        wb_clean = openpyxl.Workbook()
        wb_clean.active.title = "Cover"
        wb_clean.create_sheet("Assumptions")["A1"] = 1
        wb_clean.create_sheet("Model")["A1"] = "=Assumptions!A1"
        wb_clean.create_sheet("Checks")["A1"] = "OK"
        clean_path = _save(wb_clean, tmpdir, "clean.xlsx")
        clean_text = workbook_properties.render_properties_text(
            workbook_properties.extract_workbook_properties(wb_clean, clean_path)
        )
        assert "tab_order: 1:Cover -> 2:Assumptions -> 3:Model -> 4:Checks" in clean_text
        assert "Checks tab precedes Assumptions/Calculations" not in clean_text


def test_det_checks_registry_and_config_include_63_64_122():
    live = det_checks_pkg.live_numbers()
    assert len(live) == 25, f"expected 25 live checks, got {len(live)}: {live}"
    for num in (22, 63, 64, 65, 100, 122):
        assert num in live
        assert num in det_checks.DET_CHECK_NAMES

    rubric = json.loads(_RUBRIC_PATH.read_text(encoding="utf-8"))
    settings = det_checks.DetChecksSettings(
        enabled=True,
        live=tuple(live),
        recorded_only=(),
        excel_recalc=False,
        libreoffice_path="",
        libreoffice_timeout_s=600.0,
    )
    plan = det_checks.configured_checks(settings, rubric, _RUBRIC_PATH)
    assert len(plan) == 25
    assert all(plan[n] is True for n in (63, 64, 122))


def test_c63_non_meta_sheets_short_pnl_labels_and_question_hdr_regex():
    # _RE_QUESTION_HDR must match Q#, Q #, and Q. cleanly.
    for hdr in ("Q#", "Q #", "Q.", "Question", "Questions"):
        assert _align_common._RE_QUESTION_HDR.search(hdr), f"missed {hdr!r}"
    assert _align_common.is_qa_sheet_by_role("Sheet1", {(1, 1): "Q#", (1, 2): "Answer"})
    assert _align_common.is_qa_sheet_by_role("Sheet1", {(1, 1): "Q.", (1, 2): "Response"})

    # Non-meta financial tabs whose names contain 'cover', 'toc', 'index', or
    # 'version' as substrings must NOT be treated as meta/legend sheets.
    for name in ("Cost Recovery", "Stock Comp", "Price Index", "Conversion"):
        assert not _align_common.is_meta_or_legend_sheet(name), f"false meta: {name}"

    with tempfile.TemporaryDirectory() as tmpdir:
        for name in ("Cost Recovery", "Stock Comp", "Price Index", "Conversion"):
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = name
            ws["A5"] = "Operating Expense"
            ws["A5"].fill = PatternFill("solid", fgColor="D9E1F2")
            ws["A5"].alignment = Alignment(horizontal="center")
            p = _save(wb, tmpdir, f"non_meta_{name.replace(' ', '_')}.xlsx")
            res = det_api.grade(p, checks=[63])["Formatting/Text left-aligned"]
            assert res["decision"] == "fail", f"expected fail on {name}: {res}"

        # Centered short P&L row labels without a unit/code header must FAIL.
        wb_pnl = openpyxl.Workbook()
        ws_pnl = wb_pnl.active
        ws_pnl.title = "Model"
        ws_pnl["A1"] = "Line Item"
        ws_pnl["B1"] = "FY2025E"
        for i, lbl in enumerate(("Rev", "COGS", "GP", "SG&A", "EBIT", "Tax", "NI"), start=2):
            ws_pnl[f"A{i}"] = lbl
            ws_pnl[f"A{i}"].alignment = Alignment(horizontal="center")
            ws_pnl[f"B{i}"] = 100 * i
        p_pnl = _save(wb_pnl, tmpdir, "c63_pnl_short_labels.xlsx")
        res_pnl = det_api.grade(p_pnl, checks=[63])["Formatting/Text left-aligned"]
        assert res_pnl["decision"] == "fail", res_pnl
        assert res_pnl["stats"]["n_failing_cells"] == 7, res_pnl["stats"]


def test_c64_center_fail_distant_year_header_and_alignment_labels():
    with tempfile.TemporaryDirectory() as tmpdir:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Model"
        # Distant "Year" header at row 1 must NOT exempt centered revenue at row 31.
        ws["B1"] = "Year"
        ws["B1"].font = Font(bold=True)
        ws["B2"] = 2025
        ws["B2"].alignment = Alignment(horizontal="center")
        ws["B31"] = 4500
        ws["B31"].alignment = Alignment(horizontal="center")
        # Explicit center-aligned KPI must fail.
        ws["C5"] = 1234.56
        ws["C5"].number_format = "#,##0.00"
        ws["C5"].alignment = Alignment(horizontal="center")
        # Justify-aligned number must report justify-aligned (not left-aligned).
        ws["D5"] = 999.0
        ws["D5"].alignment = Alignment(horizontal="justify")
        # centerContinuous numeric cell passes (consistent with C63 and #74).
        ws["E1"] = 2026
        ws["E1"].alignment = Alignment(horizontal="centerContinuous")

        p = _save(wb, tmpdir, "c64_probes.xlsx")
        res = det_api.grade(p, checks=[64])["Formatting/Numbers right-aligned"]
        assert res["decision"] == "fail", res
        locs = {m["location"] for m in res["mistakes"]}
        descs = " ".join(m["description"] for m in res["mistakes"])
        assert any("B31" in loc for loc in locs), res["mistakes"]
        assert any("C5" in loc for loc in locs), res["mistakes"]
        assert any("D5" in loc for loc in locs), res["mistakes"]
        assert not any("E1" in loc for loc in locs), res["mistakes"]
        assert "justify-aligned" in descs and "left-aligned" not in descs, descs


def test_c63_c64_and_c122_end_to_end():
    with tempfile.TemporaryDirectory() as tmpdir:
        # C63 pass vs fail + inherited exemption.
        wb63 = openpyxl.Workbook()
        ws_cov = wb63.active
        ws_cov.title = "Cover"
        ws_cov["A1"] = "MODEL OVERVIEW"
        ws_cov["A1"].font = Font(size=14, bold=True)
        ws_cov["A1"].alignment = Alignment(horizontal="center")
        ws_cov["A3"] = "Section Banner"
        ws_cov["A3"].alignment = Alignment(horizontal="centerContinuous")
        ws_chk = wb63.create_sheet("Checks")
        ws_chk["A1"] = "Check"
        ws_chk["B1"] = "Status"
        ws_chk["B1"].font = Font(bold=True)
        ws_chk["B1"].alignment = Alignment(horizontal="center")
        ws_chk["A2"] = "Balance sheet balances"
        ws_chk["B2"] = "OK"
        ws_chk["B2"].alignment = Alignment(horizontal="center")
        p63_pass = _save(wb63, tmpdir, "c63_pass.xlsx")
        assert det_api.grade(p63_pass, checks=[63])["Formatting/Text left-aligned"]["decision"] == "pass"

        ws_cov["D12"] = "Questions B2:B15"
        ws_cov["D12"].alignment = Alignment(horizontal="right")
        p63_fail = _save(wb63, tmpdir, "c63_fail.xlsx")
        res63 = det_api.grade(p63_fail, checks=[63])["Formatting/Text left-aligned"]
        assert res63["decision"] == "fail"
        assert any("Cover!D12" in m["location"] for m in res63["mistakes"])
        res63_inh = det_api.grade(
            p63_fail, checks=[63], task_meta={"starting_workbook_path": p63_fail}
        )["Formatting/Text left-aligned"]
        assert res63_inh["decision"] == "pass"

        # C64 pass vs fail.
        wb64 = openpyxl.Workbook()
        ws_s = wb64.active
        ws_s.title = "Schedule"
        ws_s["A1"] = "Payment #"
        ws_s["B1"] = "Date"
        ws_s["C1"] = "Amount"
        for idx in range(1, 5):
            r = idx + 1
            ws_s[f"A{r}"] = idx
            ws_s[f"A{r}"].alignment = Alignment(horizontal="center")
            ws_s[f"B{r}"] = datetime.date(2025, idx, 1)
            ws_s[f"B{r}"].number_format = "dd-mmm-yyyy"
            ws_s[f"B{r}"].alignment = Alignment(horizontal="center")
            ws_s[f"C{r}"] = 1000.0 * idx
            ws_s[f"C{r}"].number_format = "#,##0.00"
        p64_pass = _save(wb64, tmpdir, "c64_pass.xlsx")
        assert det_api.grade(p64_pass, checks=[64])["Formatting/Numbers right-aligned"]["decision"] == "pass"

        ws_s["C6"] = 2500.0
        ws_s["C6"].number_format = "#,##0.00"
        ws_s["C6"].alignment = Alignment(horizontal="left")
        p64_fail = _save(wb64, tmpdir, "c64_fail.xlsx")
        res64 = det_api.grade(p64_fail, checks=[64])["Formatting/Numbers right-aligned"]
        assert res64["decision"] == "fail"
        assert any("Schedule!C6" in m["location"] for m in res64["mistakes"])

        # C122 pass, narrow-multisection exemption (with blank styled col 40),
        # Valuation prose-subtitle non-Q&A guard, excessive rows & cols fails.
        wb122 = openpyxl.Workbook()
        ws_c = wb122.active
        ws_c.title = "Cover"
        for r in range(1, 50):
            ws_c.cell(row=r, column=1, value=f"Line {r}")
        ws_a = wb122.create_sheet("Assumptions")
        for r in range(1, 90):
            for c in range(1, 10):
                ws_a.cell(row=r, column=c, value=r + c)
        ws_a.cell(row=1, column=40).fill = PatternFill("solid", fgColor="D9E1F2")
        ws_cf = wb122.create_sheet("Cashflows")
        for r in range(1, 60):
            for c in range(1, 18):
                ws_cf.cell(row=r, column=c, value=r * c)
        ws_cf.freeze_panes = "D6"
        ws_hid = wb122.create_sheet("HiddenCalc")
        for r in range(1, 60):
            ws_hid.cell(row=r, column=1, value=r)
        ws_hid.sheet_state = "hidden"
        p122_pass = _save(wb122, tmpdir, "c122_pass.xlsx")
        assert det_api.grade(p122_pass, checks=[122])["Structure/Freeze panes set"]["decision"] == "pass"

        ws_val = wb122.create_sheet("Valuation")
        ws_val["B2"] = "Currency $; WACC answers on Questions rounded to 4 decimals."
        for r in range(3, 55):
            for c in range(1, 20):
                ws_val.cell(row=r, column=c, value=r + c)
        p122_fail = _save(wb122, tmpdir, "c122_fail.xlsx")
        res122 = det_api.grade(p122_fail, checks=[122])["Structure/Freeze panes set"]
        assert res122["decision"] == "fail"
        assert any("Valuation" in m["location"] for m in res122["mistakes"])
        res122_inh = det_api.grade(
            p122_fail, checks=[122], task_meta={"starting_workbook_path": p122_fail}
        )["Structure/Freeze panes set"]
        assert res122_inh["decision"] == "pass"

        # Excessive frozen rows (>300 pt).
        wb_ex_r = openpyxl.Workbook()
        ws_ex_r = wb_ex_r.active
        ws_ex_r.title = "Schedule"
        ws_ex_r["A1"] = "Title"
        ws_ex_r.freeze_panes = "B25"
        p122_ex_r = _save(wb_ex_r, tmpdir, "c122_excessive_rows.xlsx")
        res122_ex_r = det_api.grade(p122_ex_r, checks=[122])["Structure/Freeze panes set"]
        assert res122_ex_r["decision"] == "fail"
        assert any("B25" in m["location"] for m in res122_ex_r["mistakes"])

        # Excessive frozen columns (>200 chars).
        wb_ex_c = openpyxl.Workbook()
        ws_ex_c = wb_ex_c.active
        ws_ex_c.title = "WideMatrix"
        ws_ex_c["A1"] = "Title"
        for col_idx in range(1, 16):
            col_ltr = openpyxl.utils.get_column_letter(col_idx)
            ws_ex_c.column_dimensions[col_ltr].width = 16.0
        ws_ex_c.freeze_panes = "P2"  # 15 * 16 = 240 chars > 200
        p122_ex_c = _save(wb_ex_c, tmpdir, "c122_excessive_cols.xlsx")
        res122_ex_c = det_api.grade(p122_ex_c, checks=[122])["Structure/Freeze panes set"]
        assert res122_ex_c["decision"] == "fail", res122_ex_c
        assert any("chars of columns" in m["description"] for m in res122_ex_c["mistakes"])


def test_det_checks_discovers_starting_workbook_for_task_meta():
    with tempfile.TemporaryDirectory() as tmpdir:
        task_dir = pathlib.Path(tmpdir)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Valuation"
        for r in range(1, 50):
            for c in range(1, 18):
                ws.cell(row=r, column=c, value=r + c)
        wb.save(task_dir / "ai_attempt.xlsx")
        (task_dir / "starting").mkdir()
        wb.save(task_dir / "starting" / "custom_case_start.xlsx")
        (task_dir / "_attempt_origin.json").write_text(
            json.dumps({"original_filename": "solution.xlsx"}), encoding="utf-8"
        )
        with mock.patch.dict(
            os.environ,
            {
                "JUDGE_SKIP_SUITABILITY": "1",
                "MBABENCHJUDGE_DET_CHECKS_ENABLED": "true",
                "MBABENCHJUDGE_DET_CHECKS_LIVE": "122",
                "MBABENCHJUDGE_DET_CHECKS_RECORDED_ONLY": "",
            },
        ):
            run = det_checks.run_det_checks(
                task_dir,
                rubric_path=_RUBRIC_PATH,
                weights_path=_WEIGHTS_PATH,
                mode="harness",
            )
        art = json.loads((task_dir / "det_checks.json").read_text(encoding="utf-8"))
        assert art["task_meta"]["starting_workbook_path"].endswith("custom_case_start.xlsx")
        assert run.summary["checks"]["Structure/Freeze panes set"]["decision"] == "pass"


def test_rubric_guidance_loads_cleanly():
    g = rubric_guidance.load_guidance(_RUBRIC_PATH)
    assert g is not None
    assert ("Structure", "Freeze panes set") in g["checks"]
    assert ("Structure", "Logical tab order") in g["checks"]
    assert ("Structure", "Buffer rows between sections") in g["checks"]
    assert "tab_order" in g["checks"][("Structure", "Logical tab order")]
    assert "typically 2 to 4 core metrics" in g["checks"][
        ("Model Outputs & Executive Summary", "Output reasonableness check")
    ]
    assert "Defined names resolve" in g["checks"][("Formatting", "Consistent color coding")]


def main() -> int:
    tests = [v for k, v in globals().items() if k.startswith("test_") and callable(v)]
    passed = 0
    for fn in tests:
        try:
            fn()
            print(f"PASS {fn.__name__}")
            passed += 1
        except Exception:
            print(f"FAIL {fn.__name__}")
            traceback.print_exc()
    print(f"\n{passed}/{len(tests)} tests passed")
    return 0 if passed == len(tests) else 1


if __name__ == "__main__":
    sys.exit(main())
