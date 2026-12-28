#!/usr/bin/env python3
"""
Validation suite for Family Culture & Heritage Steward Engine.
Runs 2 clean-room fictional benchmarks:
  1. mercer_full (4-gen GEDCOM+JSON, full v3 Co-Steward, Rites & Pace Tracker, --export-archive, --chronicle-year)
  2. oakridge_starter (1-gen JSON only, backward-compatible mode without --export-archive)
Recalculates every .xlsx via LibreOffice headless, verifies 0 formula errors across all 8 tabs,
validates .ics RFC 5545 structure, validates .docx Charter and Annual House Book, and checks all 3 archive layers.
"""

from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import List, Tuple

import openpyxl
from docx import Document

ROOT = Path(__file__).resolve().parent.parent
ENGINE = ROOT / "engine" / "family_culture_engine.py"
FIXTURES = ROOT / "tests" / "fixtures"
OUT_ROOT = ROOT / "tests" / "validation_outputs"

EXCEL_ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "Err:")


def recalc_and_check_xlsx(xlsx_path: Path) -> Tuple[bool, dict]:
    """Recalculate workbook via LibreOffice headless and verify 0 formula errors across all 8 tabs."""
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp_path = Path(tmpdir)
        binary = shutil.which("libreoffice") or shutil.which("soffice")
        mac_app = Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
        if not binary and mac_app.is_file():
            binary = str(mac_app)
        if not binary:
            return False, {"error": "Install LibreOffice Calc to recalculate and check the workbooks."}
        cmd = [
            binary, f"-env:UserInstallation={(tmp_path / 'profile').as_uri()}",
            "--headless", "--convert-to", "xlsx",
            "--outdir", str(tmp_path), str(xlsx_path),
        ]
        try:
            res = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
        except (OSError, subprocess.TimeoutExpired) as exc:
            return False, {"error": f"LibreOffice failed: {exc}"}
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

        ws_dash = wb_values["Family Dashboard"]
        # v7: dashboard rows moved (legacy sections first, lineage health below), so look KPIs up by label.
        by_label = {}
        for row in ws_dash.iter_rows(min_row=1, max_row=ws_dash.max_row):
            lbl = row[0].value
            if isinstance(lbl, str) and lbl.strip():
                by_label[lbl.strip()] = ws_dash.cell(row=row[0].row, column=2).value
        dash_vals = {
            "highest_authority": by_label.get("Highest Authority"),
            "calendar_events": by_label.get("Annual Calendar Events"),
            "pillars": by_label.get("Core Family Pillars Defined"),
            "setup": by_label.get("Plan set up"),
            "last_decision": by_label.get("Last independent decision"),
            "rites_completed": by_label.get("Completed Milestones"),
            "rites_review": by_label.get("Milestones to Review"),
            "unreviewed": by_label.get("Practices Awaiting a First Review"),
            "reviewed": by_label.get("Practices Reviewed"),
            "rites_active": by_label.get("Active Milestones (<= 1 Year)"),
            "rites_upcoming": by_label.get("Upcoming Milestones"),
            "next_milestone_year": by_label.get("Next Milestone Target Year"),
            "patrimony_holdings": by_label.get("Patrimony & Reserve Holdings Tracked"),
            "patrimony_share": by_label.get("Patrimony Share of Valued Holdings"),
            "formation_protocols": by_label.get("Formation Support Protocols Defined"),
            "living_kin": by_label.get("Living Kin & Cousins Tracked"),
            "kin_health": by_label.get("Kin Network Health Score"),
            "average_days": by_label.get("Average Days Since Last Contact"),
            "overdue_kin": by_label.get("Overdue Contacts (Action Needed)"),
            "total_lineage": by_label.get("Total Lineage Entries"),
            "proven": by_label.get("Proven Links (Direct Primary Source)"),
            "verification_rate": by_label.get("Lineage Verification Rate (Proven + Probable)"),
            "generations": by_label.get("Generations Covered"),
        }
        section_rows = {}
        for row in ws_dash.iter_rows(min_row=1, max_row=ws_dash.max_row):
            lbl = row[0].value
            if isinstance(lbl, str):
                section_rows[lbl.strip()] = row[0].row
        lineage_row = next((r for k, r in section_rows.items() if k.startswith("LINEAGE & EVIDENCE HEALTH")), None)
        legacy_rows = [r for k, r in section_rows.items() if k.startswith(("ORDER OF AUTHORITY", "CULTURE, STANDARDS", "RITES OF PASSAGE", "PATRIMONY & HOUSEHOLD"))]
        lineage_below_legacy = lineage_row is not None and bool(legacy_rows) and all(lineage_row > r for r in legacy_rows)

        expected_order = [
            "Family Dashboard",
            "Family Standards & Traditions",
            "Rites & Pace Tracker",
            "Patrimony & Household Ledger",
            "Annual Family Calendar",
            "Cousin & Kin Network",
            "Lineage Evidence Ledger",
            "Methodology & Privacy Guide",
        ]
        has_8_tabs = sheet_names == expected_order
        kpis_present = all(v is not None for k, v in dash_vals.items() if k != "next_milestone_year")
        return (len(errors) == 0 and formula_count > 0 and has_8_tabs and lineage_below_legacy and kpis_present), {
            "sheets": len(sheet_names),
            "sheet_names": sheet_names,
            "formula_count": formula_count,
            "formula_errors": errors,
            "dashboard_evaluated": dash_vals,
            "tab_order_ok": has_8_tabs,
            "lineage_below_legacy_on_dashboard": lineage_below_legacy,
            "dashboard_kpis_present": kpis_present,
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


def validate_archive(archive_dir: Path, chronicle_year: int) -> Tuple[bool, dict]:
    required_rel = [
        "README-FOR-THE-NEXT-STEWARD.md",
        "rituals/family_practices.md",
        "rituals/rites_of_passage_playbook.md",
        "rituals/alliance_house_and_marriage_formation.md",
        "houses/README-ALLIED-HOUSES.md",
        "houses/clara_mercer_s_future_family_formation/README.md",
        "houses/owen_mercer_s_future_family_formation/README.md",
        "rituals/drift_audit_and_collapse_ledger.md",
        "rituals/do_you_know_20_questions.md",
        "rituals/co_steward_retreat_agenda.md",
        f"chronicle/{chronicle_year}/house_book_{chronicle_year}.md",
        f"chronicle/{chronicle_year}/house_book_{chronicle_year}.docx",
        f"chronicle/{chronicle_year}/letters/README.md",
        f"chronicle/{chronicle_year}/letters/sealed_letters_prompts_{chronicle_year}.md",
        f"chronicle/{chronicle_year}/courtship_interview_guide.md",
        "rituals/patrimony_and_stewardship_guide.md",
        "rituals/family_prayer_and_gratitude_ledger.md",
        "rituals/reading_canon_by_age.md",
        "rituals/co_steward_10min_review.md",
        "lineage/family_data.json",
        "lineage/verification_guardrails.md",
    ]
    missing = [r for r in required_rel if not (archive_dir / r).exists()]
    charter_files = list((archive_dir / "charter").glob("*.docx")) if (archive_dir / "charter").exists() else []
    lineage_xlsx = list((archive_dir / "lineage").glob("*.xlsx")) if (archive_dir / "lineage").exists() else []

    hb_docx = archive_dir / f"chronicle/{chronicle_year}/house_book_{chronicle_year}.docx"
    hb_ok = False
    if hb_docx.exists():
        hb_doc = Document(hb_docx)
        hb_text = "\n".join(p.text for p in hb_doc.paragraphs)
        hb_ok = f"ANNUAL HOUSE BOOK & CHRONICLE — {chronicle_year}" in hb_text and "Drift Audit" in hb_text

    ok = len(missing) == 0 and len(charter_files) >= 1 and len(lineage_xlsx) >= 1 and hb_ok
    return ok, {
        "missing_files": missing,
        "charter_docx_count": len(charter_files),
        "lineage_xlsx_count": len(lineage_xlsx),
        "house_book_docx_ok": hb_ok,
    }


def _docx_text(path: Path) -> str:
    doc = Document(path)
    text = "\n".join(p.text for p in doc.paragraphs)
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                text += "\n" + cell.text
    return text


def validate_v7(out_dir: Path, slug: str, expect_archive: bool, chronicle_year: int) -> Tuple[bool, dict]:
    """Check the v7 legacy-first and authority/duty additions."""
    checks: dict = {}
    charter = _docx_text(out_dir / f"{slug}_family_charter_and_stories.docx")
    checks["charter_order_of_authority_above_pillars"] = (
        "OUR ORDER OF AUTHORITY" in charter
        and "OUR CORE PILLARS" in charter
        and charter.index("OUR ORDER OF AUTHORITY") < charter.index("OUR CORE PILLARS")
    )
    checks["charter_marriage_restraint"] = "Marriage Standards — Restraint & Duty" in charter
    md = (out_dir / f"{slug}_family_charter_and_stories.md").read_text(encoding="utf-8")
    checks["charter_md_legacy_heading"] = "Family Legacy Charter" in md and md.index("## Order of Authority") < md.index("## Core Pillars")
    wb = openpyxl.load_workbook(out_dir / f"{slug}_family_steward.xlsx")
    rites_hdr = [c.value for c in wb["Rites & Pace Tracker"][6]]
    checks["rites_restraint_column"] = "Restraint & Duty (v7)" in rites_hdr
    pat_hdr = [c.value for c in wb["Patrimony & Household Ledger"][5]]
    checks["patrimony_purpose_and_steward_columns"] = "Stated Purpose (v7)" in pat_hdr and "Prepared Steward (v7)" in pat_hdr
    pat = wb["Patrimony & Household Ledger"]
    money_blank = all(
        pat.cell(row=r, column=4).value in (None, "")
        for r in range(6, pat.max_row + 1)
        if str(pat.cell(row=r, column=1).value or "").startswith(("PAT-", "SUP-"))
    )
    checks["patrimony_money_cells_blank"] = money_blank
    summary = json.loads((out_dir / f"{slug}_summary.json").read_text(encoding="utf-8"))
    keys = list(summary.keys())
    checks["summary_legacy_before_lineage"] = "legacy_summary" in keys and keys.index("legacy_summary") < keys.index("lineage_summary")
    checks["summary_no_absolute_paths"] = "/workspace/" not in json.dumps(summary.get("outputs", {}))
    if expect_archive:
        arch = out_dir / f"{slug}_archive"
        hb = _docx_text(arch / f"chronicle/{chronicle_year}/house_book_{chronicle_year}.docx")
        checks["house_book_beyond_household_private"] = "Beyond the Household (Local & Private)" in hb
        checks["house_book_drift_authority_question"] = "overrule the family's highest standard" in hb
        readme = (arch / "README-FOR-THE-NEXT-STEWARD.md").read_text(encoding="utf-8")
        checks["archive_readme_8_tab_and_modules"] = "7-tab" not in readme and "8-tab" in readme and "v6 living-household modules" in readme and "v7 additions" in readme
        rites_md = (arch / "rituals/rites_of_passage_playbook.md").read_text(encoding="utf-8")
        checks["rites_playbook_restraint"] = "Restraint & Duty at Each Rite" in rites_md
    return all(checks.values()), checks


def validate_v8(out_dir: Path, slug: str, expect_archive: bool) -> Tuple[bool, dict]:
    """Check the v8 optional Die Well addition (defaults shown for fixtures without die_well)."""
    checks: dict = {}
    charter = _docx_text(out_dir / f"{slug}_family_charter_and_stories.docx")
    checks["charter_die_well_brief"] = (
        "Die Well" in charter and "die well" in charter
        and "OUR CORE PILLARS" in charter and charter.index("OUR CORE PILLARS") < charter.index("Die Well")
        and "OUR ORDER OF AUTHORITY" in charter
    )
    md = (out_dir / f"{slug}_family_charter_and_stories.md").read_text(encoding="utf-8")
    checks["charter_md_die_well"] = "## Die Well" in md and md.index("## Core Pillars") < md.index("## Die Well")
    wb = openpyxl.load_workbook(out_dir / f"{slug}_family_steward.xlsx")
    pat = wb["Patrimony & Household Ledger"]
    col_a = [str(pat.cell(row=r, column=1).value or "") for r in range(1, pat.max_row + 1)]
    checks["patrimony_die_well_section"] = any(v.startswith("SECTION C: DIE WELL") for v in col_a)
    labels = [str(pat.cell(row=r, column=2).value or "") for r in range(1, pat.max_row + 1)]
    checks["patrimony_die_well_items"] = all(
        lbl in labels for lbl in (
            "Living Well Now, in Light of Death", "Spiritual Preparation", "Reconciling Relationships",
            "Preparing Heirs and the Handoff to the Next Steward", "Funeral or Memorial Wishes",
            "Where End-of-Life Documents Are Kept",
        )
    )
    checks["tab_count_unchanged_8"] = len(wb.sheetnames) == 8
    if expect_archive:
        dw_path = out_dir / f"{slug}_archive" / "rituals" / "die_well.md"
        dw = dw_path.read_text(encoding="utf-8") if dw_path.exists() else ""
        checks["archive_die_well_module"] = all(
            k in dw for k in ("Die Well", "Spiritual Preparation", "Reconciling Relationships",
                              "Handoff to the Next Steward", "Funeral or Memorial Wishes",
                              "Where End-of-Life Documents Are Kept", "not legal, medical, or estate-planning advice")
        )
        readme = (out_dir / f"{slug}_archive" / "README-FOR-THE-NEXT-STEWARD.md").read_text(encoding="utf-8")
        checks["archive_readme_v8"] = "v8 addition" in readme and "rituals/die_well.md" in readme
    return all(checks.values()), checks


def validate_v9(out_dir: Path, slug: str, expect_archive: bool) -> Tuple[bool, dict]:
    """Check the v9 optional 'What Our History Gives the Next Generation' guide."""
    checks: dict = {}
    wb = openpyxl.load_workbook(out_dir / f"{slug}_family_steward.xlsx")
    checks["tab_count_unchanged_8"] = len(wb.sheetnames) == 8
    if expect_archive:
        arch = out_dir / f"{slug}_archive"
        md_path = arch / "rituals" / "what_our_history_gives_the_next_generation.md"
        dx_path = arch / "rituals" / "what_our_history_gives_the_next_generation.docx"
        md = md_path.read_text(encoding="utf-8") if md_path.exists() else ""
        checks["archive_history_guide_md"] = all(
            k in md for k in ("What Our History Gives the Next Generation", "Lesson for the next generation",
                              "Practice to carry on", "Life stage", "Question or resource", "Evidence grade")
        )
        checks["archive_history_guide_docx"] = dx_path.exists() and "What Our History Gives the Next Generation" in _docx_text(dx_path)
        checks["archive_history_guide_uses_stories"] = "Arthur Mercer" in md and "Small-Shop Supply-Chain Setback" in md
        checks["archive_history_guide_open_prompts"] = ("(Write the lesson this gives the next generation" in md) or ("Draft for the family to confirm" in md)
        readme = (arch / "README-FOR-THE-NEXT-STEWARD.md").read_text(encoding="utf-8")
        checks["archive_readme_v9"] = "v9 addition" in readme and "what_our_history_gives_the_next_generation.md" in readme
    return all(checks.values()), checks


def outs_slug(summary: dict) -> str:
    name = str(summary["outputs"]["workbook_xlsx"]).split("/")[-1]
    return name[: -len("_family_steward.xlsx")]


def run_case(name: str, args: List[str], expect_archive: bool = False, chronicle_year: int = 2026) -> Tuple[bool, dict]:
    out_dir = OUT_ROOT / name
    out_dir.mkdir(parents=True, exist_ok=True)
    cmd = [sys.executable, str(ENGINE), "--outdir", str(out_dir), "--as-of", "2026-12-26"] + args
    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
    if proc.returncode != 0:
        return False, {"case": name, "error": proc.stderr or proc.stdout}

    summary = json.loads(proc.stdout)
    outs = dict(summary["outputs"])
    # v7 writes output paths relative to the summary's folder; resolve them for file checks.
    for key in ("workbook_xlsx", "calendar_ics", "charter_docx", "charter_md", "summary_json", "archive_dir"):
        if outs.get(key) and not Path(outs[key]).is_absolute():
            outs[key] = str((out_dir / outs[key]).resolve())

    xlsx_ok, xlsx_info = recalc_and_check_xlsx(Path(outs["workbook_xlsx"]))
    ics_ok, ics_info = validate_ics(Path(outs["calendar_ics"]))
    docx_ok, docx_info = validate_docx(Path(outs["charter_docx"]))
    md_ok = Path(outs["charter_md"]).exists() and Path(outs["charter_md"]).stat().st_size > 200

    arch_ok = True
    arch_info = None
    if expect_archive:
        arch_dir = Path(outs.get("archive_dir", ""))
        arch_ok, arch_info = validate_archive(arch_dir, chronicle_year)

    v7_ok, v7_info = validate_v7(out_dir, outs_slug(summary), expect_archive, chronicle_year)
    v8_ok, v8_info = validate_v8(out_dir, outs_slug(summary), expect_archive)
    v9_ok, v9_info = validate_v9(out_dir, outs_slug(summary), expect_archive)
    if "error" in xlsx_info:
        return False, {"case": name, "error": xlsx_info["error"]}
    dash = xlsx_info["dashboard_evaluated"]
    worksheet = (out_dir / outs["family_practices_md"]).read_text(encoding="utf-8")
    if expect_archive:
        hb = arch_dir / f"chronicle/{chronicle_year}/house_book_{chronicle_year}"
        practice_ok = (
            (dash["rites_completed"], dash["rites_review"], dash["unreviewed"], dash["reviewed"]) == (1, 1, 1, 3)
            and dash["setup"] == "YES" and "apprentice chose" in dash["last_decision"]
            and summary["legacy_summary"]["independent_decisions_reported"] == 1
            and dash["patrimony_holdings"] == 2 and dash["formation_protocols"] == 0
            and abs(dash["kin_health"] - summary["cousin_network_summary"]["health_score"]) < 0.0001
            and "A beginner in town still has a place" in worksheet
            and "Clara will ask the neighbor first" in worksheet
            and worksheet == (arch_dir / "rituals/family_practices.md").read_text(encoding="utf-8")
            and all("2026-05-18 · Adapt" in text and "2026-11-29 · Keep" in text
                    and "fixed a second tire unaided" in text and "What survives our absence?" in text
                    for text in (hb.with_suffix(".md").read_text(encoding="utf-8"), _docx_text(hb.with_suffix(".docx"))))
        )
    else:
        practice_ok = (
            (dash["rites_completed"], dash["rites_review"], dash["unreviewed"], dash["reviewed"]) == (0, 0, 0, 0)
            and dash["setup"] == "YES" and dash["last_decision"] == "None recorded"
            and dash["patrimony_holdings"] == dash["formation_protocols"] == 0
            and dash["kin_health"] == dash["average_days"] == dash["patrimony_share"] == "Unassessed"
            and summary["cousin_network_summary"]["health_score"] is None
            and "Choose one practice" in worksheet
        )
    all_ok = practice_ok and xlsx_ok and ics_ok and docx_ok and md_ok and arch_ok and v7_ok and v8_ok and v9_ok
    return all_ok, {
        "practice_ok": practice_ok,
        "v9_ok": v9_ok,
        "v9": v9_info,
        "v8_ok": v8_ok,
        "v8": v8_info,
        "v7_ok": v7_ok,
        "v7": v7_info,
        "case": name,
        "pass": all_ok,
        "xlsx_ok": xlsx_ok,
        "xlsx": xlsx_info,
        "ics_ok": ics_ok,
        "ics": ics_info,
        "docx_ok": docx_ok,
        "docx": docx_info,
        "md_ok": md_ok,
        "archive_ok": arch_ok,
        "archive": arch_info,
    }


def main() -> int:
    cases = [
        (
            "mercer_full",
            [
                "--family-name", "Mercer Family",
                "--gedcom", str(FIXTURES / "mercer_family.ged"),
                "--family-json", str(FIXTURES / "mercer_family.json"),
                "--export-archive",
                "--chronicle-year", "2026",
            ],
            True,
            2026,
        ),
        (
            "oakridge_starter",
            [
                "--family-name", "Oakridge Family",
                "--family-json", str(FIXTURES / "oakridge_starter.json"),
            ],
            False,
            2026,
        ),
    ]

    results = []
    overall_ok = True
    for cname, cargs, exp_arch, cyear in cases:
        ok, info = run_case(cname, cargs, expect_archive=exp_arch, chronicle_year=cyear)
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
        print(f"  Practice and rite checks: {'PASS' if r['practice_ok'] else 'FAIL'}")
        x = r["xlsx"]
        print(f"  Workbook (.xlsx): {'PASS' if r['xlsx_ok'] else 'FAIL'} | {x['sheets']} tabs | {x['formula_count']} live formulas | {len(x['formula_errors'])} LibreOffice formula errors")
        if x["formula_errors"]:
            print(f"    FORMULA ERRORS: {x['formula_errors']}")
        print(f"    Dashboard evaluated: {x['dashboard_evaluated']}")
        ic = r["ics"]
        print(f"  Calendar (.ics):  {'PASS' if r['ics_ok'] else 'FAIL'} | {ic['vevent_count']} VEVENTs | {ic['rrule_yearly_count']} RRULE:FREQ=YEARLY | CRLF={ic['has_crlf']}")
        dx = r["docx"]
        print(f"  Charter (.docx):  {'PASS' if r['docx_ok'] else 'FAIL'} | {dx['paragraphs']} paragraphs | {dx['tables']} tables | missing={dx['missing_sections']}")
        print(f"  Markdown (.md):   {'PASS' if r['md_ok'] else 'FAIL'}")
        print(f"  Tab order / dashboard: order_ok={x.get('tab_order_ok')} | lineage_below_legacy={x.get('lineage_below_legacy_on_dashboard')}")
        v7 = r.get("v7") or {}
        print(f"  v7 checks:        {'PASS' if r.get('v7_ok') else 'FAIL'} | failed={[k for k, v in v7.items() if not v]}")
        v8 = r.get("v8") or {}
        print(f"  v8 checks:        {'PASS' if r.get('v8_ok') else 'FAIL'} | failed={[k for k, v in v8.items() if not v]}")
        v9 = r.get("v9") or {}
        print(f"  v9 checks:        {'PASS' if r.get('v9_ok') else 'FAIL'} | failed={[k for k, v in v9.items() if not v]}")
        if r["archive"] is not None:
            ar = r["archive"]
            print(f"  3-Layer Archive:  {'PASS' if r['archive_ok'] else 'FAIL'} | missing={ar['missing_files']} | house_book_docx_ok={ar['house_book_docx_ok']}")

    print("\n" + "=" * 72)
    print(f"OVERALL VALIDATION RESULT: {'PASS (100%)' if overall_ok else 'FAIL'}")
    print("=" * 72)
    return 0 if overall_ok else 1


if __name__ == "__main__":
    sys.exit(main())
