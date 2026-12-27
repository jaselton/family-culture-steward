#!/usr/bin/env python3
"""
Validation suite for Family Culture & Heritage Steward Engine.
Runs 2 clean-room fictional benchmarks (4-generation Mercer Family with GEDCOM+JSON,
and 1-generation Oakridge Family starter), recalculates every .xlsx via LibreOffice
headless, verifies 0 formula errors, validates .ics RFC 5545 structure, and checks .docx.
"""

from __future__ import annotations

import json
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import List, Tuple

import openpyxl
from docx import Document

ROOT = Path(__file__).resolve().parents[1]
ENGINE = ROOT / "engine" / "family_culture_engine.py"
FIXTURES = ROOT / "tests" / "fixtures"
OUT_ROOT = ROOT / "tests" / "validation_outputs"

EXCEL_ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "Err:")


def recalc_and_check_xlsx(xlsx_path: Path) -> Tuple[bool, dict]:
    """Recalculate workbook via LibreOffice headless and verify 0 formula errors."""
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp_path = Path(tmpdir)
        cmd = [
            "libreoffice", "--headless", "--convert-to", "xlsx",
            "--outdir", str(tmp_path), str(xlsx_path),
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
        if res.returncode != 0:
            return False, {"error": f"LibreOffice failed: {res.stderr}"}

        recalc_file = tmp_path / xlsx_path.name
        if not recalc_file.exists():
            return False, {"error": f"Recalculated file not found: {recalc_file}"}

        wb_formulas = openpyxl.load_workbook(xlsx_path, data_only=False)
        wb_values = openpyxl.load_workbook(recalc_file, data_only=True)

        formula_count = 0
        errors: List[str] = []
        sheet_names = wb_values.sheetnames

        for sname in sheet_names:
            ws_f = wb_formulas[sname]
            ws_v = wb_values[sname]
            for row in ws_f.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and cell.value.startswith("="):
                        formula_count += 1
            for row in ws_v.iter_rows():
                for cell in row:
                    val = cell.value
                    if isinstance(val, str):
                        for err in EXCEL_ERRORS:
                            if err in val:
                                errors.append(f"{sname}!{cell.coordinate}={val}")

        # Grab Dashboard key evaluated values
        ws_dash = wb_values["Family Dashboard"]
        dash_vals = {
            "total_lineage": ws_dash["B7"].value,
            "proven": ws_dash["B8"].value,
            "verification_rate": ws_dash["B12"].value,
            "generations": ws_dash["B13"].value,
            "living_kin": ws_dash["B16"].value,
            "overdue_kin": ws_dash["B19"].value,
            "calendar_events": ws_dash["B24"].value,
            "pillars": ws_dash["B26"].value,
            "readiness": ws_dash["B27"].value,
        }

        return (len(errors) == 0 and formula_count > 0), {
            "sheets": len(sheet_names),
            "formula_count": formula_count,
            "formula_errors": errors,
            "dashboard_evaluated": dash_vals,
        }


def validate_ics(ics_path: Path) -> Tuple[bool, dict]:
    raw = ics_path.read_bytes()
    text = raw.decode("utf-8")
    has_crlf = "\r\n" in text
    begin_cal = text.startswith("BEGIN:VCALENDAR\r\n")
    end_cal = text.strip().endswith("END:VCALENDAR")
    begin_ev = text.count("BEGIN:VEVENT")
    end_ev = text.count("END:VEVENT")
    rrule_yearly = text.count("RRULE:FREQ=YEARLY")
    ok = has_crlf and begin_cal and end_cal and begin_ev > 0 and begin_ev == end_ev and rrule_yearly == begin_ev
    return ok, {
        "has_crlf": has_crlf,
        "begin_vcalendar": begin_cal,
        "end_vcalendar": end_cal,
        "vevent_count": begin_ev,
        "rrule_yearly_count": rrule_yearly,
    }


def validate_docx(docx_path: Path) -> Tuple[bool, dict]:
    doc = Document(docx_path)
    full_text = "\n".join(p.text for p in doc.paragraphs)
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                full_text += "\n" + cell.text
    required = [
        "FAMILY CHARTER",
        "Living Ancestor Stories",
        "Quarterly Extended-Family Digest",
        "Family Reunion Planning Checklist",
    ]
    missing = [r for r in required if r not in full_text]
    ok = len(missing) == 0 and len(doc.paragraphs) > 10 and len(doc.tables) >= 2
    return ok, {
        "paragraphs": len(doc.paragraphs),
        "tables": len(doc.tables),
        "missing_sections": missing,
    }


def run_case(name: str, args: List[str]) -> Tuple[bool, dict]:
    out_dir = OUT_ROOT / name
    out_dir.mkdir(parents=True, exist_ok=True)
    cmd = [sys.executable, str(ENGINE), "--outdir", str(out_dir), "--as-of", "2026-12-26"] + args
    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
    if proc.returncode != 0:
        return False, {"case": name, "error": proc.stderr or proc.stdout}

    summary = json.loads(proc.stdout)
    outs = summary["outputs"]

    xlsx_ok, xlsx_info = recalc_and_check_xlsx(Path(outs["workbook_xlsx"]))
    ics_ok, ics_info = validate_ics(Path(outs["calendar_ics"]))
    docx_ok, docx_info = validate_docx(Path(outs["charter_docx"]))
    md_ok = Path(outs["charter_md"]).exists() and Path(outs["charter_md"]).stat().st_size > 200

    all_ok = xlsx_ok and ics_ok and docx_ok and md_ok
    return all_ok, {
        "case": name,
        "pass": all_ok,
        "xlsx_ok": xlsx_ok,
        "xlsx": xlsx_info,
        "ics_ok": ics_ok,
        "ics": ics_info,
        "docx_ok": docx_ok,
        "docx": docx_info,
        "md_ok": md_ok,
    }


def main() -> int:
    cases = [
        (
            "mercer_full",
            [
                "--family-name", "Mercer Family",
                "--gedcom", str(FIXTURES / "mercer_family.ged"),
                "--family-json", str(FIXTURES / "mercer_family.json"),
            ],
        ),
        (
            "oakridge_starter",
            [
                "--family-name", "Oakridge Family",
                "--family-json", str(FIXTURES / "oakridge_starter.json"),
            ],
        ),
    ]

    results = []
    overall_ok = True
    for cname, cargs in cases:
        ok, info = run_case(cname, cargs)
        results.append(info)
        if not ok:
            overall_ok = False

    print("=" * 72)
    print("FAMILY CULTURE & HERITAGE STEWARD — VALIDATION SCORECARD")
    print("=" * 72)
    for r in results:
        status = "PASS" if r.get("pass") else "FAIL"
        print(f"\n[{status}] Benchmark Case: {r['case']}")
        if "error" in r:
            print(f"  ERROR: {r['error']}")
            continue
        x = r["xlsx"]
        print(f"  Workbook (.xlsx): {'PASS' if r['xlsx_ok'] else 'FAIL'} | {x['sheets']} tabs | {x['formula_count']} live formulas | {len(x['formula_errors'])} LibreOffice formula errors")
        print(f"    Dashboard evaluated: {x['dashboard_evaluated']}")
        ic = r["ics"]
        print(f"  Calendar (.ics):  {'PASS' if r['ics_ok'] else 'FAIL'} | {ic['vevent_count']} VEVENTs | {ic['rrule_yearly_count']} RRULE:FREQ=YEARLY | CRLF={ic['has_crlf']}")
        dx = r["docx"]
        print(f"  Charter (.docx):  {'PASS' if r['docx_ok'] else 'FAIL'} | {dx['paragraphs']} paragraphs | {dx['tables']} tables | missing={dx['missing_sections']}")
        print(f"  Markdown (.md):   {'PASS' if r['md_ok'] else 'FAIL'}")

    print("\n" + "=" * 72)
    print(f"OVERALL VALIDATION RESULT: {'PASS (100%)' if overall_ok else 'FAIL'}")
    print("=" * 72)
    return 0 if overall_ok else 1


if __name__ == "__main__":
    sys.exit(main())
