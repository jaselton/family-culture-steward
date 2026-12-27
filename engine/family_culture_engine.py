#!/usr/bin/env python3
"""
Family Culture & Heritage Steward Engine
========================================
Clean-room CLI tool that turns a family's GEDCOM (.ged) and/or structured JSON/CSV
into four concrete, shareable heritage deliverables:
  1. Live-formula Excel workbook (<slug>_family_steward.xlsx)
  2. Printable Family Charter & Ancestor Story Book (<slug>_family_charter_and_stories.docx + .md)
  3. Importable RFC 5545 annual calendar (<slug>_family_heritage.ics)
  4. Machine-readable summary (<slug>_summary.json)

Zero hardcoded family data. 100% generic and brand-neutral.
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
from datetime import date, datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor


# ---------------------------------------------------------------------------
# Constants & Palette (Warm Editorial)
# ---------------------------------------------------------------------------
NAVY_HEX = "1B365D"
FOREST_HEX = "2D5A4A"
GOLD_HEX = "8C6D1F"
CREAM_HEX = "F8F6F0"
WHITE_HEX = "FFFFFF"
BORDER_HEX = "D6D3C9"
TEXT_DARK_HEX = "222222"
TEXT_MUTED_HEX = "555555"

STATUS_STYLES = {
    "Proven": ("E6F4EA", "1E4620"),
    "CURRENT": ("E6F4EA", "1E4620"),
    "Probable": ("FEF7E0", "7A4F01"),
    "DUE SOON": ("FEF7E0", "7A4F01"),
    "Unverified": ("FCE8E6", "8C1D18"),
    "OVERDUE": ("FCE8E6", "8C1D18"),
    "Disproved": ("F3E5F5", "4A148C"),
}

MONTH_MAP = {
    "JAN": 1, "FEB": 2, "MAR": 3, "APR": 4, "MAY": 5, "JUN": 6,
    "JUL": 7, "AUG": 8, "SEP": 9, "OCT": 10, "NOV": 11, "DEC": 12,
}

MONTH_NAMES = [
    "", "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December",
]


def slugify(name: str) -> str:
    s = re.sub(r"[^a-zA-Z0-9]+", "_", name.strip().lower()).strip("_")
    return s or "family"


def normalize_name(name: str) -> str:
    return re.sub(r"\s+", " ", name.replace("/", " ").strip()).lower()


def parse_gedcom_date(raw: str) -> Tuple[Optional[int], Optional[int], Optional[int]]:
    """Parse common GEDCOM date formats like '14 MAY 1892', 'ABT 1850', '1920-07-04'."""
    if not raw:
        return None, None, None
    s = raw.strip().upper()
    m_iso = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})$", s)
    if m_iso:
        return int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
    m_dmy = re.search(r"(\d{1,2})\s+([A-Z]{3})\s+(\d{4})", s)
    if m_dmy and m_dmy.group(2) in MONTH_MAP:
        return int(m_dmy.group(3)), MONTH_MAP[m_dmy.group(2)], int(m_dmy.group(1))
    m_my = re.search(r"([A-Z]{3})\s+(\d{4})", s)
    if m_my and m_my.group(1) in MONTH_MAP:
        return int(m_my.group(2)), MONTH_MAP[m_my.group(1)], None
    m_y = re.search(r"(\d{4})", s)
    if m_y:
        return int(m_y.group(1)), None, None
    return None, None, None


def parse_iso_date(raw: Optional[str]) -> Optional[date]:
    if not raw:
        return None
    try:
        return date.fromisoformat(raw.strip()[:10])
    except ValueError:
        return None


# ---------------------------------------------------------------------------
# GEDCOM Parser (Standard Library)
# ---------------------------------------------------------------------------
def parse_gedcom(path: Path) -> Dict[str, Any]:
    """Parse GEDCOM 5.5/5.5.1 INDI and FAM records into structured lineage entries."""
    individuals: Dict[str, Dict[str, Any]] = {}
    families: Dict[str, Dict[str, Any]] = {}

    current_type: Optional[str] = None
    current_id: Optional[str] = None
    current_event: Optional[str] = None

    with path.open("r", encoding="utf-8-sig", errors="replace") as f:
        for raw_line in f:
            line = raw_line.strip()
            if not line:
                continue
            parts = line.split(" ", 2)
            if len(parts) < 2:
                continue
            try:
                level = int(parts[0])
            except ValueError:
                continue

            if level == 0:
                current_event = None
                if len(parts) == 3 and parts[2] == "INDI":
                    current_type = "INDI"
                    current_id = parts[1].strip("@")
                    individuals[current_id] = {
                        "id": current_id,
                        "name": "",
                        "sex": "",
                        "birth_date": "",
                        "birth_place": "",
                        "death_date": "",
                        "death_place": "",
                        "sources": [],
                        "notes": [],
                        "famc": [],
                        "fams": [],
                    }
                elif len(parts) == 3 and parts[2] == "FAM":
                    current_type = "FAM"
                    current_id = parts[1].strip("@")
                    families[current_id] = {
                        "id": current_id,
                        "husb": None,
                        "wife": None,
                        "chil": [],
                        "marr_date": "",
                        "marr_place": "",
                    }
                else:
                    current_type = None
                    current_id = None
                continue

            tag = parts[1]
            val = parts[2].strip() if len(parts) == 3 else ""

            if current_type == "INDI" and current_id:
                rec = individuals[current_id]
                if level == 1:
                    current_event = None
                    if tag == "NAME" and not rec["name"]:
                        rec["name"] = re.sub(r"\s+", " ", val.replace("/", " ").strip())
                    elif tag == "SEX":
                        rec["sex"] = val
                    elif tag in ("BIRT", "DEAT"):
                        current_event = tag
                    elif tag == "NOTE":
                        rec["notes"].append(val)
                    elif tag == "SOUR":
                        rec["sources"].append(val.strip("@"))
                    elif tag == "FAMC":
                        rec["famc"].append(val.strip("@"))
                    elif tag == "FAMS":
                        rec["fams"].append(val.strip("@"))
                elif level == 2 and current_event:
                    if current_event == "BIRT":
                        if tag == "DATE":
                            rec["birth_date"] = val
                        elif tag == "PLAC":
                            rec["birth_place"] = val
                    elif current_event == "DEAT":
                        if tag == "DATE":
                            rec["death_date"] = val
                        elif tag == "PLAC":
                            rec["death_place"] = val
                elif level == 2 and tag == "CONT" and rec["notes"]:
                    rec["notes"][-1] += " " + val

            elif current_type == "FAM" and current_id:
                fam = families[current_id]
                if level == 1:
                    current_event = None
                    if tag == "HUSB":
                        fam["husb"] = val.strip("@")
                    elif tag == "WIFE":
                        fam["wife"] = val.strip("@")
                    elif tag == "CHIL":
                        fam["chil"].append(val.strip("@"))
                    elif tag == "MARR":
                        current_event = "MARR"
                elif level == 2 and current_event == "MARR":
                    if tag == "DATE":
                        fam["marr_date"] = val
                    elif tag == "PLAC":
                        fam["marr_place"] = val

    parent_of: Dict[str, List[str]] = {iid: [] for iid in individuals}
    children_of: Dict[str, List[str]] = {iid: [] for iid in individuals}
    for fam in families.values():
        parents = [p for p in (fam["husb"], fam["wife"]) if p and p in individuals]
        for ch in fam["chil"]:
            if ch in individuals:
                for p in parents:
                    parent_of[ch].append(p)
                    children_of[p].append(ch)

    gen: Dict[str, int] = {}
    leaves = [iid for iid, chs in children_of.items() if not chs]
    if not leaves and individuals:
        leaves = list(individuals.keys())[:1]

    queue: List[Tuple[str, int]] = [(iid, 1) for iid in leaves]
    while queue:
        iid, g = queue.pop(0)
        if iid not in gen or g > gen[iid]:
            gen[iid] = g
            for p in parent_of.get(iid, []):
                queue.append((p, g + 1))

    for iid in individuals:
        individuals[iid]["generation"] = gen.get(iid, 1)
        parents = [individuals[p]["name"] for p in parent_of.get(iid, []) if p in individuals]
        children = [individuals[c]["name"] for c in children_of.get(iid, []) if c in individuals]
        if parents:
            individuals[iid]["link_tested"] = f"{individuals[iid]['name']} -> {', '.join(parents)}"
        elif children:
            individuals[iid]["link_tested"] = f"Ancestor of {', '.join(children)}"
        else:
            individuals[iid]["link_tested"] = f"{individuals[iid]['name']} (root entry)"

    return {"individuals": individuals, "families": families}


# ---------------------------------------------------------------------------
# Data Loading & Merging
# ---------------------------------------------------------------------------
def load_csv_members(path: Path) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            rows.append({k.strip(): (v.strip() if isinstance(v, str) else v) for k, v in row.items() if k})
    return rows


def merge_family_data(
    family_name: str,
    gedcom_path: Optional[Path],
    json_path: Optional[Path],
    csv_path: Optional[Path],
) -> Dict[str, Any]:
    data: Dict[str, Any] = {
        "family_name": family_name,
        "motto": "Faithful to our roots, generous to our kin, steadfast in our standards.",
        "mission": (
            f"The {family_name} exists to pass down a living culture of character, "
            "service, curiosity, and enduring kinship across generations."
        ),
        "lineage": [],
        "cousins": [],
        "calendar_events": [],
        "pillars": [],
        "stories": [],
        "reunion_next": {},
    }

    if json_path and json_path.exists():
        with json_path.open("r", encoding="utf-8") as f:
            loaded = json.load(f)
        for key in ("family_name", "motto", "mission", "reunion_next"):
            if loaded.get(key):
                data[key] = loaded[key]
        for key in ("lineage", "cousins", "calendar_events", "pillars", "stories"):
            if loaded.get(key):
                data[key] = list(loaded[key])

    if family_name:
        data["family_name"] = family_name

    if csv_path and csv_path.exists():
        for idx, row in enumerate(load_csv_members(csv_path), start=1):
            data["cousins"].append({
                "id": row.get("id") or f"KIN-CSV-{idx:03d}",
                "name": row.get("name", "Unknown Relative"),
                "branch": row.get("branch", "Main Branch"),
                "relationship": row.get("relationship", "Relative"),
                "location": row.get("location", ""),
                "channel": row.get("channel", "Phone / Text"),
                "last_contact": row.get("last_contact", ""),
                "cadence_days": int(row.get("cadence_days") or 90),
                "notes": row.get("notes", ""),
            })

    if gedcom_path and gedcom_path.exists():
        ged = parse_gedcom(gedcom_path)
        existing_by_id = {str(x.get("id", "")): x for x in data["lineage"] if x.get("id")}
        existing_by_name = {normalize_name(x.get("name", "")): x for x in data["lineage"] if x.get("name")}

        for iid, ind in ged["individuals"].items():
            match = existing_by_id.get(iid) or existing_by_name.get(normalize_name(ind["name"]))
            birth_str = " — ".join(p for p in (ind["birth_date"], ind["birth_place"]) if p)
            death_str = " — ".join(p for p in (ind["death_date"], ind["death_place"]) if p)
            if match:
                match.setdefault("id", iid)
                if not match.get("generation"):
                    match["generation"] = ind["generation"]
                if not match.get("birth") and birth_str:
                    match["birth"] = birth_str
                if not match.get("death") and death_str:
                    match["death"] = death_str
                if not match.get("link_tested"):
                    match["link_tested"] = ind["link_tested"]
            else:
                has_source = bool(ind["sources"])
                grade = "Probable" if has_source else "Unverified"
                citation = "; ".join(ind["sources"]) if has_source else "GEDCOM import (no primary citation attached)"
                entry = {
                    "id": iid,
                    "name": ind["name"] or f"Individual {iid}",
                    "generation": ind["generation"],
                    "link_tested": ind["link_tested"],
                    "grade": grade,
                    "birth": birth_str,
                    "death": death_str,
                    "citation": citation,
                    "source_tier": 2 if has_source else 5,
                    "next_record": "Locate original vital record or census image" if not has_source else "Verify original image",
                    "notes": " ".join(ind["notes"]),
                }
                data["lineage"].append(entry)

            existing_titles = {e.get("title", "").lower() for e in data["calendar_events"]}
            by, bm, bd = parse_gedcom_date(ind["birth_date"])
            if bm and bd:
                is_deceased = bool(ind["death_date"]) or (by is not None and by < 1925)
                ev_type = "Ancestor Anniversary" if is_deceased else "Birthday"
                title = f"{ind['name']} — {'Birth Anniversary' if is_deceased else 'Birthday'}"
                if title.lower() not in existing_titles:
                    data["calendar_events"].append({
                        "month": bm,
                        "day": bd,
                        "type": ev_type,
                        "title": title,
                        "person_or_pillar": ind["name"],
                        "year_origin": str(by or ""),
                        "prompt": (
                            f"Share one verified fact or story about {ind['name']} at dinner."
                            if is_deceased
                            else f"Call or send a handwritten note to {ind['name']}."
                        ),
                    })
                    existing_titles.add(title.lower())

        existing_titles = {e.get("title", "").lower() for e in data["calendar_events"]}
        for fam in ged["families"].values():
            my, mm, md = parse_gedcom_date(fam["marr_date"])
            if mm and md:
                h_name = ged["individuals"].get(fam["husb"] or "", {}).get("name", "")
                w_name = ged["individuals"].get(fam["wife"] or "", {}).get("name", "")
                couple = " & ".join(n for n in (h_name, w_name) if n) or f"Family {fam['id']}"
                title = f"{couple} — Wedding Anniversary"
                if title.lower() not in existing_titles:
                    data["calendar_events"].append({
                        "month": mm,
                        "day": md,
                        "type": "Wedding Anniversary",
                        "title": title,
                        "person_or_pillar": couple,
                        "year_origin": str(my or ""),
                        "prompt": f"Remember the marriage of {couple} ({fam['marr_place'] or 'family record'}).",
                    })
                    existing_titles.add(title.lower())

    if not data["pillars"]:
        data["pillars"] = [
            {
                "pillar": "Faith & Character",
                "standard": "Speak the truth, keep your word, and anchor the home in gratitude.",
                "weekly_practice": "Sunday family dinner with a shared blessing and gratitude round.",
                "annual_tradition": "New Year's Eve reading of the Family Charter.",
                "milestones": "Ages 6-12: memorize family motto; Ages 13-18: lead dinner table discussion; Adult: mentor a younger cousin.",
                "steward": "Parents & Elders",
            },
            {
                "pillar": "Service & Duty",
                "standard": "Leave every community, neighbor, and table better than you found it.",
                "weekly_practice": "One unprompted act of service inside or outside the home.",
                "annual_tradition": "Thanksgiving week community service project together.",
                "milestones": "Ages 6-12: neighbor chore; Ages 13-18: lead a service project; Adult: civic or parish leadership.",
                "steward": "Whole Family",
            },
            {
                "pillar": "Physical Grit",
                "standard": "Build strong bodies, embrace hard outdoor work, and finish what you start.",
                "weekly_practice": "Family walk, hike, or outdoor workout every weekend.",
                "annual_tradition": "Annual family hike, 5K, or campout.",
                "milestones": "Ages 6-12: first 3-mile hike; Ages 13-18: complete a backcountry trip or endurance race; Adult: keep training.",
                "steward": "Family Activity Lead",
            },
            {
                "pillar": "Intellectual Ambition",
                "standard": "Read deeply, ask hard questions, and verify claims against primary sources.",
                "weekly_practice": "Read aloud or share one book/history insight at the table.",
                "annual_tradition": "Summer family reading list shared across cousins.",
                "milestones": "Ages 6-12: read one biography/year; Ages 13-18: interview an elder and write their story; Adult: steward the archive.",
                "steward": "Family Historian",
            },
            {
                "pillar": "Extended Kinship",
                "standard": "Cousins are a lifelong network, not strangers who share a surname.",
                "weekly_practice": "Call, text, or write one extended relative each week.",
                "annual_tradition": "Quarterly family digest and biennial cousin reunion.",
                "milestones": "Ages 6-12: write postcards to cousins; Ages 13-18: help organize reunion games; Adult: host a branch gathering.",
                "steward": "Cousin Network Coordinator",
            },
        ]

    data["lineage"].sort(key=lambda x: (int(x.get("generation") or 99), str(x.get("name", ""))))
    data["calendar_events"].sort(key=lambda x: (int(x.get("month") or 12), int(x.get("day") or 31), str(x.get("title", ""))))

    return data


# ---------------------------------------------------------------------------
# Styling Helpers for openpyxl
# ---------------------------------------------------------------------------
def _thin_border() -> Border:
    side = Side(border_style="thin", color=BORDER_HEX)
    return Border(left=side, right=side, top=side, bottom=side)


def _header_border() -> Border:
    side = Side(border_style="thin", color=NAVY_HEX)
    bottom = Side(border_style="medium", color=GOLD_HEX)
    return Border(left=side, right=side, top=side, bottom=bottom)


def _style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(row=1, column=1, value=title)
    c1.font = Font(name="Georgia", size=15, bold=True, color=WHITE_HEX)
    c1.fill = PatternFill("solid", fgColor=NAVY_HEX)
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 30

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c2 = ws.cell(row=2, column=1, value=subtitle)
    c2.font = Font(name="Calibri", size=10, italic=True, color=WHITE_HEX)
    c2.fill = PatternFill("solid", fgColor=FOREST_HEX)
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20


def _auto_fit(ws, min_width: int = 12, max_width: int = 48) -> None:
    for col_cells in ws.columns:
        col_letter = get_column_letter(col_cells[0].column)
        max_len = 0
        for cell in col_cells:
            if cell.row in (1, 2):
                continue
            val = cell.value
            if val is None:
                continue
            s = str(val)
            if s.startswith("="):
                s = "OVERDUE / 100.0%"
            lines = s.split("\n")
            longest = max(len(ln) for ln in lines) if lines else 0
            if longest > max_len:
                max_len = longest
        ws.column_dimensions[col_letter].width = max(min_width, min(max_width, max_len + 4))


def _apply_status_style(cell, value: str) -> None:
    style = STATUS_STYLES.get(value)
    if style:
        bg, fg = style
        cell.fill = PatternFill("solid", fgColor=bg)
        cell.font = Font(name="Calibri", size=10, bold=True, color=fg)
        cell.alignment = Alignment(horizontal="center", vertical="center")


# ---------------------------------------------------------------------------
# Deliverable 1: Live-Formula Excel Workbook
# ---------------------------------------------------------------------------
def build_workbook(data: Dict[str, Any], out_path: Path, as_of: date) -> None:
    wb = openpyxl.Workbook()

    ws_dash = wb.active
    ws_dash.title = "Family Dashboard"
    ws_lineage = wb.create_sheet("Lineage Evidence Ledger")
    ws_cousins = wb.create_sheet("Cousin & Kin Network")
    ws_cal = wb.create_sheet("Annual Family Calendar")
    ws_pillars = wb.create_sheet("Family Standards & Traditions")
    ws_guide = wb.create_sheet("Methodology & Privacy Guide")

    family_name = data["family_name"]
    thin = _thin_border()
    hdr_border = _header_border()
    zebra = PatternFill("solid", fgColor=CREAM_HEX)
    white_fill = PatternFill("solid", fgColor=WHITE_HEX)
    hdr_fill = PatternFill("solid", fgColor=NAVY_HEX)
    subhdr_fill = PatternFill("solid", fgColor=FOREST_HEX)
    hdr_font = Font(name="Calibri", size=10, bold=True, color=WHITE_HEX)
    body_font = Font(name="Calibri", size=10, color=TEXT_DARK_HEX)
    bold_font = Font(name="Calibri", size=10, bold=True, color=TEXT_DARK_HEX)

    # ------------------------------------------------------------------
    # Tab 2: Lineage Evidence Ledger
    # ------------------------------------------------------------------
    lin_headers = [
        "ID", "Full Name", "Generation", "Parent/Child Link Tested", "Evidence Grade",
        "Birth Date & Place", "Death Date & Place", "Primary Source Citation",
        "Source Tier (1-5)", "Next Record to Pull", "Research Notes",
    ]
    _style_banner(
        ws_lineage, len(lin_headers),
        f"{family_name} — Lineage Evidence Ledger",
        "Evidence-first genealogy tracker: Proven / Probable / Unverified / Disproved. Leads are never proof.",
    )
    for col_idx, h in enumerate(lin_headers, start=1):
        c = ws_lineage.cell(row=4, column=col_idx, value=h)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = hdr_border
    ws_lineage.row_dimensions[4].height = 24

    lin_start = 5
    lineage_rows = data["lineage"]
    for idx, item in enumerate(lineage_rows):
        r = lin_start + idx
        vals = [
            item.get("id", f"ANC-{idx+1:03d}"),
            item.get("name", ""),
            int(item.get("generation") or 1),
            item.get("link_tested", ""),
            item.get("grade", "Unverified"),
            item.get("birth", ""),
            item.get("death", ""),
            item.get("citation", ""),
            int(item.get("source_tier") or 5),
            item.get("next_record", ""),
            item.get("notes", ""),
        ]
        fill = zebra if idx % 2 == 1 else white_fill
        for col_idx, val in enumerate(vals, start=1):
            c = ws_lineage.cell(row=r, column=col_idx, value=val)
            c.font = body_font
            c.fill = fill
            c.border = thin
            if col_idx in (1, 3, 9):
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx == 5:
                _apply_status_style(c, str(val))
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_lineage.row_dimensions[r].height = 26

    lin_end = max(lin_start, lin_start + len(lineage_rows) - 1)
    lin_sum_row = lin_end + 2
    ws_lineage.cell(row=lin_sum_row, column=1, value="SUMMARY").font = bold_font
    ws_lineage.cell(row=lin_sum_row, column=2, value=f"=COUNTA(B{lin_start}:B{lin_end})").font = bold_font
    ws_lineage.cell(row=lin_sum_row, column=3, value="Total Entries").font = Font(name="Calibri", size=9, italic=True, color=TEXT_MUTED_HEX)
    ws_lineage.cell(row=lin_sum_row, column=4, value="Proven:").font = bold_font
    ws_lineage.cell(row=lin_sum_row, column=5, value=f'=COUNTIF(E{lin_start}:E{lin_end},"Proven")').font = bold_font
    ws_lineage.cell(row=lin_sum_row, column=6, value="Probable:").font = bold_font
    ws_lineage.cell(row=lin_sum_row, column=7, value=f'=COUNTIF(E{lin_start}:E{lin_end},"Probable")').font = bold_font
    ws_lineage.cell(row=lin_sum_row, column=8, value="Unverified:").font = bold_font
    ws_lineage.cell(row=lin_sum_row, column=9, value=f'=COUNTIF(E{lin_start}:E{lin_end},"Unverified")').font = bold_font
    ws_lineage.cell(row=lin_sum_row, column=10, value="Disproved:").font = bold_font
    ws_lineage.cell(row=lin_sum_row, column=11, value=f'=COUNTIF(E{lin_start}:E{lin_end},"Disproved")').font = bold_font
    ws_lineage.freeze_panes = "A5"
    _auto_fit(ws_lineage)

    # ------------------------------------------------------------------
    # Tab 3: Cousin & Kin Network
    # ------------------------------------------------------------------
    kin_headers = [
        "Kin ID", "Name", "Family Branch", "Relationship", "City / Region",
        "Preferred Channel", "Last Contact Date", "Target Cadence (Days)",
        "Days Since Contact", "Outreach Status", "Notes & Milestones",
    ]
    _style_banner(
        ws_cousins, len(kin_headers),
        f"{family_name} — Cousin & Kin Network",
        "Keep extended family a real network rather than strangers who share a surname. Formulas reference Dashboard As-Of Date.",
    )
    for col_idx, h in enumerate(kin_headers, start=1):
        c = ws_cousins.cell(row=4, column=col_idx, value=h)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = hdr_border
    ws_cousins.row_dimensions[4].height = 24

    kin_start = 5
    cousins = data["cousins"]
    for idx, kin in enumerate(cousins):
        r = kin_start + idx
        last_dt = parse_iso_date(kin.get("last_contact"))
        cadence = int(kin.get("cadence_days") or 90)
        days_formula = f"=IF(G{r}=\"\",\"\",MAX(0,'Family Dashboard'!$B$4-G{r}))"
        status_formula = f"=IF(G{r}=\"\",\"OVERDUE\",IF(I{r}>H{r},\"OVERDUE\",IF(I{r}>=H{r}*0.8,\"DUE SOON\",\"CURRENT\")))"
        vals = [
            kin.get("id", f"KIN-{idx+1:03d}"),
            kin.get("name", ""),
            kin.get("branch", "Main Branch"),
            kin.get("relationship", "Cousin"),
            kin.get("location", ""),
            kin.get("channel", "Phone / Text"),
            last_dt if last_dt else "",
            cadence,
            days_formula,
            status_formula,
            kin.get("notes", ""),
        ]
        fill = zebra if idx % 2 == 1 else white_fill
        if last_dt is None:
            expected_status = "OVERDUE"
        else:
            delta = max(0, (as_of - last_dt).days)
            if delta > cadence:
                expected_status = "OVERDUE"
            elif delta >= cadence * 0.8:
                expected_status = "DUE SOON"
            else:
                expected_status = "CURRENT"

        for col_idx, val in enumerate(vals, start=1):
            c = ws_cousins.cell(row=r, column=col_idx, value=val)
            c.font = body_font
            c.fill = fill
            c.border = thin
            if col_idx in (1, 8, 9):
                c.alignment = Alignment(horizontal="center", vertical="center")
                if col_idx in (8, 9):
                    c.number_format = "0"
            elif col_idx == 7:
                c.alignment = Alignment(horizontal="center", vertical="center")
                if last_dt:
                    c.number_format = "yyyy-mm-dd"
            elif col_idx == 10:
                _apply_status_style(c, expected_status)
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_cousins.row_dimensions[r].height = 24

    kin_end = max(kin_start, kin_start + len(cousins) - 1)
    kin_sum_row = kin_end + 2
    ws_cousins.cell(row=kin_sum_row, column=1, value="SUMMARY").font = bold_font
    ws_cousins.cell(row=kin_sum_row, column=2, value=f"=COUNTA(B{kin_start}:B{kin_end})").font = bold_font
    ws_cousins.cell(row=kin_sum_row, column=3, value="Living Kin Tracked").font = Font(name="Calibri", size=9, italic=True, color=TEXT_MUTED_HEX)
    ws_cousins.cell(row=kin_sum_row, column=8, value="Avg Days:").font = bold_font
    avg_c = ws_cousins.cell(
        row=kin_sum_row, column=9,
        value=f"=IF(COUNT(I{kin_start}:I{kin_end})=0,0,AVERAGE(I{kin_start}:I{kin_end}))",
    )
    avg_c.font = bold_font
    avg_c.number_format = "0.0"
    ws_cousins.cell(row=kin_sum_row, column=10, value=f'=COUNTIF(J{kin_start}:J{kin_end},"OVERDUE")').font = bold_font
    ws_cousins.cell(row=kin_sum_row, column=11, value="Overdue Contacts").font = Font(name="Calibri", size=9, italic=True, color=TEXT_MUTED_HEX)
    ws_cousins.freeze_panes = "A5"
    _auto_fit(ws_cousins)

    # ------------------------------------------------------------------
    # Tab 4: Annual Family Calendar
    # ------------------------------------------------------------------
    cal_headers = [
        "Month", "Day", "Event Type", "Event Title",
        "Person / Pillar", "Year / Origin", "Dinner-Table Prompt / How We Celebrate",
    ]
    _style_banner(
        ws_cal, len(cal_headers),
        f"{family_name} — Annual Family Calendar",
        "Recurring birthdays, weddings, ancestor anniversaries ('On This Day'), and annual traditions.",
    )
    for col_idx, h in enumerate(cal_headers, start=1):
        c = ws_cal.cell(row=4, column=col_idx, value=h)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = hdr_border
    ws_cal.row_dimensions[4].height = 24

    cal_start = 5
    cal_events = data["calendar_events"]
    for idx, ev in enumerate(cal_events):
        r = cal_start + idx
        m_num = int(ev.get("month") or 1)
        d_num = int(ev.get("day") or 1)
        vals = [
            MONTH_NAMES[m_num] if 1 <= m_num <= 12 else str(m_num),
            d_num,
            ev.get("type", "Annual Tradition"),
            ev.get("title", ""),
            ev.get("person_or_pillar", ""),
            ev.get("year_origin", ""),
            ev.get("prompt", ""),
        ]
        fill = zebra if idx % 2 == 1 else white_fill
        for col_idx, val in enumerate(vals, start=1):
            c = ws_cal.cell(row=r, column=col_idx, value=val)
            c.font = body_font
            c.fill = fill
            c.border = thin
            if col_idx in (1, 2, 6):
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_cal.row_dimensions[r].height = 24

    cal_end = max(cal_start, cal_start + len(cal_events) - 1)
    cal_sum_row = cal_end + 2
    ws_cal.cell(row=cal_sum_row, column=1, value="TOTAL").font = bold_font
    ws_cal.cell(row=cal_sum_row, column=2, value=f"=COUNTA(D{cal_start}:D{cal_end})").font = bold_font
    ws_cal.cell(row=cal_sum_row, column=3, value="Ancestor Anniv:").font = bold_font
    ws_cal.cell(row=cal_sum_row, column=4, value=f'=COUNTIF(C{cal_start}:C{cal_end},"Ancestor Anniversary")').font = bold_font
    ws_cal.cell(row=cal_sum_row, column=5, value="Birthdays:").font = bold_font
    ws_cal.cell(row=cal_sum_row, column=6, value=f'=COUNTIF(C{cal_start}:C{cal_end},"Birthday")').font = bold_font
    ws_cal.freeze_panes = "A5"
    _auto_fit(ws_cal)

    # ------------------------------------------------------------------
    # Tab 5: Family Standards & Traditions
    # ------------------------------------------------------------------
    pil_headers = [
        "Pillar", "Core Standard", "Weekly / Daily Practice",
        "Annual Tradition", "Age-Tiered Milestones (6-12 / 13-18 / Adult)", "Steward / Owner",
    ]
    _style_banner(
        ws_pillars, len(pil_headers),
        f"{family_name} — Family Standards & Traditions",
        "Build a family culture, not just a family tree. Concrete practices that turn values into generational habits.",
    )
    for col_idx, h in enumerate(pil_headers, start=1):
        c = ws_pillars.cell(row=4, column=col_idx, value=h)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = hdr_border
    ws_pillars.row_dimensions[4].height = 24

    pil_start = 5
    pillars = data["pillars"]
    for idx, p in enumerate(pillars):
        r = pil_start + idx
        vals = [
            p.get("pillar", ""),
            p.get("standard", ""),
            p.get("weekly_practice", ""),
            p.get("annual_tradition", ""),
            p.get("milestones", ""),
            p.get("steward", ""),
        ]
        fill = zebra if idx % 2 == 1 else white_fill
        for col_idx, val in enumerate(vals, start=1):
            c = ws_pillars.cell(row=r, column=col_idx, value=val)
            c.font = bold_font if col_idx == 1 else body_font
            c.fill = fill
            c.border = thin
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_pillars.row_dimensions[r].height = 38

    pil_end = max(pil_start, pil_start + len(pillars) - 1)
    pil_sum_row = pil_end + 2
    ws_pillars.cell(row=pil_sum_row, column=1, value="TOTAL PILLARS").font = bold_font
    ws_pillars.cell(row=pil_sum_row, column=2, value=f"=COUNTA(A{pil_start}:A{pil_end})").font = bold_font
    ws_pillars.freeze_panes = "A5"
    _auto_fit(ws_pillars)

    # ------------------------------------------------------------------
    # Tab 6: Methodology & Privacy Guide
    # ------------------------------------------------------------------
    _style_banner(
        ws_guide, 3,
        f"{family_name} — Methodology & Privacy Guide",
        "Primary-source evidence grading rubric and family privacy rules.",
    )
    guide_rows = [
        ("SECTION 1: EVIDENCE GRADING RUBRIC", "", ""),
        ("Proven", "Tier 1-2 Direct Proof", "Child-to-parent link rests on at least one original or reliable derivative record naming the relationship (birth/baptism, marriage naming parents, will/probate, pension, death certificate naming parents) with no unresolved conflict."),
        ("Probable", "Indirect Agreement", "Two or more independent indirect sources agree (census households, land deeds, cited scholarly compiled genealogy) without a direct parent-child statement."),
        ("Unverified", "Leads Only — Never Proof", "Rested only on online member trees, unsourced memorials, family lore, or not yet searched. Keep in the ledger as a research target; never present as proven fact."),
        ("Disproved", "Contradicted by Higher Source", "A higher-grade primary record directly contradicts the claimed link. Document the conflict so future relatives do not repeat the error."),
        ("", "", ""),
        ("SECTION 2: SOURCE HIERARCHY (TIERS 1-5)", "", ""),
        ("Tier 1", "Original Record Image", "Parish register, civil vital record, probate/will, deed, military pension file, original census image."),
        ("Tier 2", "Reliable Derivative", "Official state/county index or transcript of an original record, published town vital records."),
        ("Tier 3", "Scholarly Compiled Work", "Peer-reviewed genealogical journals or cited compiled works referencing original records."),
        ("Tier 4", "Older Uncited Compilations", "19th-century county histories or uncited family books; useful clues requiring primary confirmation."),
        ("Tier 5", "Member Trees & Family Lore", "Online user trees, unsourced gravesite bios, oral tradition. Preserve lore separately from verified history."),
        ("", "", ""),
        ("SECTION 3: LIVING RELATIVES PRIVACY RULES", "", ""),
        ("Keep Contact Info Private", "Never Publish Living Kin", "Do not store Social Security numbers, bank info, or private medical details in this workbook. Keep street addresses, phone numbers, and personal emails restricted to immediate family."),
        ("Sharing Outside Family", "Strip Living Kin Tab", "Before sharing this workbook with genealogical societies or distant researchers, remove the 'Cousin & Kin Network' tab and redact birth dates of living people."),
        ("Consent for Stories", "Living Elders", "Ask living relatives for permission before including their personal stories or photos in a quarterly family digest."),
    ]
    for idx, (col1, col2, col3) in enumerate(guide_rows, start=4):
        c1 = ws_guide.cell(row=idx, column=1, value=col1)
        c2 = ws_guide.cell(row=idx, column=2, value=col2)
        c3 = ws_guide.cell(row=idx, column=3, value=col3)
        if col1.startswith("SECTION"):
            ws_guide.merge_cells(start_row=idx, start_column=1, end_row=idx, end_column=3)
            c1.font = hdr_font
            c1.fill = subhdr_fill
            c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            ws_guide.row_dimensions[idx].height = 22
        elif col1 == "":
            ws_guide.row_dimensions[idx].height = 10
        else:
            c1.font = bold_font
            c2.font = bold_font
            c3.font = body_font
            if col1 in STATUS_STYLES:
                _apply_status_style(c1, col1)
            for cc in (c1, c2, c3):
                cc.border = thin
                if cc is not c1 or col1 not in STATUS_STYLES:
                    cc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            ws_guide.row_dimensions[idx].height = 34
    ws_guide.column_dimensions["A"].width = 24
    ws_guide.column_dimensions["B"].width = 26
    ws_guide.column_dimensions["C"].width = 88

    # ------------------------------------------------------------------
    # Tab 1: Family Dashboard (Live Cross-Sheet Formulas)
    # ------------------------------------------------------------------
    _style_banner(
        ws_dash, 4,
        f"{family_name} — Family Culture & Heritage Dashboard",
        f"Motto: {data['motto']}",
    )

    ws_dash.cell(row=4, column=1, value="As-Of Date").font = bold_font
    c_asof = ws_dash.cell(row=4, column=2, value=as_of)
    c_asof.number_format = "yyyy-mm-dd"
    c_asof.font = bold_font
    c_asof.alignment = Alignment(horizontal="center", vertical="center")
    c_asof.fill = PatternFill("solid", fgColor=CREAM_HEX)
    c_asof.border = thin
    ws_dash.cell(row=4, column=3, value="Live Reference Date for Outreach Cadence").font = Font(name="Calibri", size=9, italic=True, color=TEXT_MUTED_HEX)
    ws_dash.row_dimensions[4].height = 22

    ws_dash.merge_cells("A6:D6")
    s1 = ws_dash.cell(row=6, column=1, value="LINEAGE & EVIDENCE HEALTH")
    s1.font = hdr_font
    s1.fill = hdr_fill
    s1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[6].height = 22

    lin_kpis = [
        ("Total Lineage Entries", f"=COUNTA('Lineage Evidence Ledger'!B{lin_start}:B{lin_end})", "0", "Ancestors & family members in evidence ledger"),
        ("Proven Links (Direct Primary Source)", f"=COUNTIF('Lineage Evidence Ledger'!E{lin_start}:E{lin_end},\"Proven\")", "0", "Backed by Tier 1-2 original or derivative records"),
        ("Probable Links (Indirect Agreement)", f"=COUNTIF('Lineage Evidence Ledger'!E{lin_start}:E{lin_end},\"Probable\")", "0", "Supported by 2+ independent indirect sources"),
        ("Unverified Links (Research Queue)", f"=COUNTIF('Lineage Evidence Ledger'!E{lin_start}:E{lin_end},\"Unverified\")", "0", "Leads only — do not teach as proven fact"),
        ("Disproved Claims Flagged", f"=COUNTIF('Lineage Evidence Ledger'!E{lin_start}:E{lin_end},\"Disproved\")", "0", "Contradicted by higher-grade primary source"),
        ("Lineage Verification Rate (Proven + Probable)", "=IF(B7=0,0,(B8+B9)/B7)", "0.0%", "Share of ledger backed by primary or corroborating records"),
        ("Generations Covered", f"=IF(COUNT('Lineage Evidence Ledger'!C{lin_start}:C{lin_end})=0,0,MAX('Lineage Evidence Ledger'!C{lin_start}:C{lin_end}))", "0", "Highest generation number tracked in ledger"),
    ]
    for offset, (label, formula, num_fmt, note) in enumerate(lin_kpis):
        r = 7 + offset
        fill = zebra if offset % 2 == 1 else white_fill
        c_l = ws_dash.cell(row=r, column=1, value=label)
        c_v = ws_dash.cell(row=r, column=2, value=formula)
        c_n = ws_dash.cell(row=r, column=3, value=note)
        ws_dash.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
        c_l.font = bold_font if offset in (0, 5) else body_font
        c_v.font = bold_font
        c_v.number_format = num_fmt
        c_v.alignment = Alignment(horizontal="center", vertical="center")
        c_n.font = Font(name="Calibri", size=9, italic=True, color=TEXT_MUTED_HEX)
        for col_i in range(1, 5):
            cell = ws_dash.cell(row=r, column=col_i)
            cell.fill = fill
            cell.border = thin
        ws_dash.row_dimensions[r].height = 22

    ws_dash.merge_cells("A15:D15")
    s2 = ws_dash.cell(row=15, column=1, value="EXTENDED FAMILY & COUSIN NETWORK")
    s2.font = hdr_font
    s2.fill = subhdr_fill
    s2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[15].height = 22

    kin_kpis = [
        ("Living Kin & Cousins Tracked", f"=COUNTA('Cousin & Kin Network'!B{kin_start}:B{kin_end})", "0", "Extended family members in outreach directory"),
        ("Current Contacts (On Cadence)", f"=COUNTIF('Cousin & Kin Network'!J{kin_start}:J{kin_end},\"CURRENT\")", "0", "Contacted within target cadence"),
        ("Due Soon (>= 80% of Cadence)", f"=COUNTIF('Cousin & Kin Network'!J{kin_start}:J{kin_end},\"DUE SOON\")", "0", "Reach out in the next 1-2 weeks"),
        ("Overdue Contacts (Action Needed)", f"=COUNTIF('Cousin & Kin Network'!J{kin_start}:J{kin_end},\"OVERDUE\")", "0", "Past target cadence — schedule a call or note"),
        ("Kin Network Health Score", "=IF(B16=0,1,B17/B16)", "0.0%", "Percentage of living kin currently on cadence"),
        ("Average Days Since Last Contact", f"=IF(COUNT('Cousin & Kin Network'!I{kin_start}:I{kin_end})=0,0,AVERAGE('Cousin & Kin Network'!I{kin_start}:I{kin_end}))", "0.0", "Mean days elapsed across tracked kin"),
    ]
    for offset, (label, formula, num_fmt, note) in enumerate(kin_kpis):
        r = 16 + offset
        fill = zebra if offset % 2 == 1 else white_fill
        c_l = ws_dash.cell(row=r, column=1, value=label)
        c_v = ws_dash.cell(row=r, column=2, value=formula)
        c_n = ws_dash.cell(row=r, column=3, value=note)
        ws_dash.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
        c_l.font = bold_font if offset in (0, 4) else body_font
        c_v.font = bold_font
        c_v.number_format = num_fmt
        c_v.alignment = Alignment(horizontal="center", vertical="center")
        c_n.font = Font(name="Calibri", size=9, italic=True, color=TEXT_MUTED_HEX)
        for col_i in range(1, 5):
            cell = ws_dash.cell(row=r, column=col_i)
            cell.fill = fill
            cell.border = thin
        ws_dash.row_dimensions[r].height = 22

    ws_dash.merge_cells("A23:D23")
    s3 = ws_dash.cell(row=23, column=1, value="CULTURE, STANDARDS & ANNUAL RHYTHM")
    s3.font = hdr_font
    s3.fill = hdr_fill
    s3.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[23].height = 22

    cult_kpis = [
        ("Annual Calendar Events", f"=COUNTA('Annual Family Calendar'!D{cal_start}:D{cal_end})", "0", "Birthdays, ancestor anniversaries, traditions & reunions"),
        ("Ancestor Anniversaries ('On This Day')", f"=COUNTIF('Annual Family Calendar'!C{cal_start}:C{cal_end},\"Ancestor Anniversary\")", "0", "Calendar moments to tell living ancestor stories"),
        ("Core Family Pillars Defined", f"=COUNTA('Family Standards & Traditions'!A{pil_start}:A{pil_end})", "0", "Shared standards passed down across generations"),
        ("Overall Culture Readiness", "=IF(AND(B24>0,B26>0,B16>=0),\"ACTIVE\",\"STARTER\")", "@", "ACTIVE once standards and calendar rhythm are populated"),
    ]
    for offset, (label, formula, num_fmt, note) in enumerate(cult_kpis):
        r = 24 + offset
        fill = zebra if offset % 2 == 1 else white_fill
        c_l = ws_dash.cell(row=r, column=1, value=label)
        c_v = ws_dash.cell(row=r, column=2, value=formula)
        c_n = ws_dash.cell(row=r, column=3, value=note)
        ws_dash.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
        c_l.font = body_font
        c_v.font = bold_font
        if num_fmt != "@":
            c_v.number_format = num_fmt
        c_v.alignment = Alignment(horizontal="center", vertical="center")
        c_n.font = Font(name="Calibri", size=9, italic=True, color=TEXT_MUTED_HEX)
        for col_i in range(1, 5):
            cell = ws_dash.cell(row=r, column=col_i)
            cell.fill = fill
            cell.border = thin
        ws_dash.row_dimensions[r].height = 22

    ws_dash.column_dimensions["A"].width = 44
    ws_dash.column_dimensions["B"].width = 18
    ws_dash.column_dimensions["C"].width = 34
    ws_dash.column_dimensions["D"].width = 24
    ws_dash.freeze_panes = "A6"

    wb.save(out_path)


# ---------------------------------------------------------------------------
# Deliverable 2: Printable Family Charter & Ancestor Story Book (.docx + .md)
# ---------------------------------------------------------------------------
def _set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def _set_cell_margins(cell, top=100, bottom=100, left=140, right=140) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def build_charter_and_stories(data: Dict[str, Any], docx_path: Path, md_path: Path, as_of: date) -> None:
    family_name = data["family_name"]
    motto = data["motto"]
    mission = data["mission"]
    pillars = data["pillars"]
    stories = data["stories"]
    cal_events = data["calendar_events"]
    reunion = data.get("reunion_next") or {}

    navy_rgb = RGBColor(0x1B, 0x36, 0x5D)
    forest_rgb = RGBColor(0x2D, 0x5A, 0x4A)
    gold_rgb = RGBColor(0x8C, 0x6D, 0x1F)
    dark_rgb = RGBColor(0x22, 0x22, 0x22)
    muted_rgb = RGBColor(0x55, 0x55, 0x55)

    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.65)
        section.bottom_margin = Inches(0.65)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)

    # ---------------- PAGE 1: ONE-PAGE PRINTABLE FAMILY CHARTER ----------------
    p_kicker = doc.add_paragraph()
    p_kicker.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_kicker.paragraph_format.space_after = Pt(2)
    rk = p_kicker.add_run("FAMILY CHARTER & LIVING STANDARDS")
    rk.font.name = "Calibri"
    rk.font.size = Pt(10)
    rk.font.bold = True
    rk.font.color.rgb = gold_rgb

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_after = Pt(4)
    rt = p_title.add_run(f"The {family_name}" if not family_name.lower().startswith("the ") else family_name)
    rt.font.name = "Georgia"
    rt.font.size = Pt(24)
    rt.font.bold = True
    rt.font.color.rgb = navy_rgb

    p_motto = doc.add_paragraph()
    p_motto.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_motto.paragraph_format.space_after = Pt(10)
    rm = p_motto.add_run(f"“{motto}”")
    rm.font.name = "Georgia"
    rm.font.size = Pt(12)
    rm.font.italic = True
    rm.font.color.rgb = forest_rgb

    tbl_m = doc.add_table(rows=1, cols=1)
    tbl_m.autofit = True
    cell_m = tbl_m.cell(0, 0)
    _set_cell_shading(cell_m, CREAM_HEX)
    _set_cell_margins(cell_m, top=120, bottom=120, left=180, right=180)
    pm = cell_m.paragraphs[0]
    pm.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pm.paragraph_format.space_after = Pt(0)
    rm_txt = pm.add_run(mission)
    rm_txt.font.name = "Georgia"
    rm_txt.font.size = Pt(10.5)
    rm_txt.font.color.rgb = dark_rgb

    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(8)
    p_sp.paragraph_format.space_after = Pt(4)
    r_h1 = p_sp.add_run("OUR CORE PILLARS & SHARED STANDARDS")
    r_h1.font.name = "Calibri"
    r_h1.font.size = Pt(11)
    r_h1.font.bold = True
    r_h1.font.color.rgb = navy_rgb

    tbl_p = doc.add_table(rows=1 + len(pillars), cols=3)
    tbl_p.style = "Table Grid"
    headers_p = ["Pillar", "Our Standard", "How We Live It (Weekly & Annual)"]
    for ci, h in enumerate(headers_p):
        c = tbl_p.cell(0, ci)
        _set_cell_shading(c, NAVY_HEX)
        _set_cell_margins(c, top=70, bottom=70, left=100, right=100)
        p = c.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = "Calibri"
        r.font.size = Pt(9.5)
        r.font.bold = True
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for idx, pil in enumerate(pillars, start=1):
        bg = CREAM_HEX if idx % 2 == 0 else WHITE_HEX
        row_vals = [
            pil.get("pillar", ""),
            pil.get("standard", ""),
            f"Weekly: {pil.get('weekly_practice', '')}\nAnnual: {pil.get('annual_tradition', '')}",
        ]
        for ci, val in enumerate(row_vals):
            c = tbl_p.cell(idx, ci)
            _set_cell_shading(c, bg)
            _set_cell_margins(c, top=60, bottom=60, left=100, right=100)
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(val)
            r.font.name = "Calibri"
            r.font.size = Pt(9)
            r.font.bold = (ci == 0)
            r.font.color.rgb = navy_rgb if ci == 0 else dark_rgb

    p_foot = doc.add_paragraph()
    p_foot.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_foot.paragraph_format.space_before = Pt(12)
    rf = p_foot.add_run(f"Affirmed by the {family_name}  •  Living Charter Edition ({as_of.year})")
    rf.font.name = "Georgia"
    rf.font.size = Pt(9)
    rf.font.italic = True
    rf.font.color.rgb = muted_rgb

    doc.add_page_break()

    # ---------------- FOLLOWING PAGES: LIVING ANCESTOR STORIES ----------------
    h_st = doc.add_paragraph()
    h_st.paragraph_format.space_after = Pt(4)
    r_st = h_st.add_run("Living Ancestor Stories — “On This Day in Our Family”")
    r_st.font.name = "Georgia"
    r_st.font.size = Pt(16)
    r_st.font.bold = True
    r_st.font.color.rgb = navy_rgb

    p_st_intro = doc.add_paragraph()
    p_st_intro.paragraph_format.space_after = Pt(10)
    ri = p_st_intro.add_run(
        "Short, dinner-table-ready stories tied to real calendar anniversaries. "
        "Every entry separates primary-source verified facts from unverified family lore."
    )
    ri.font.name = "Calibri"
    ri.font.size = Pt(10)
    ri.font.italic = True
    ri.font.color.rgb = muted_rgb

    if not stories:
        p_none = doc.add_paragraph()
        p_none.add_run(
            "No ancestor stories have been added yet. Start with one grandparent or great-grandparent: "
            "gather one verified record (census, marriage, military, or letter), pick a calendar date, "
            "and write a 2-minute story to read at the dinner table."
        ).font.name = "Calibri"
    else:
        for st in stories:
            p_sh = doc.add_paragraph()
            p_sh.paragraph_format.space_before = Pt(8)
            p_sh.paragraph_format.space_after = Pt(2)
            r_date = p_sh.add_run(f"{st.get('calendar_date', 'Family Milestone')}  |  ")
            r_date.font.name = "Calibri"
            r_date.font.size = Pt(10)
            r_date.font.bold = True
            r_date.font.color.rgb = gold_rgb
            r_name = p_sh.add_run(f"{st.get('ancestor_name', 'Ancestor')} ({st.get('generation_label', 'Ancestor')})")
            r_name.font.name = "Georgia"
            r_name.font.size = Pt(13)
            r_name.font.bold = True
            r_name.font.color.rgb = navy_rgb

            p_badge = doc.add_paragraph()
            p_badge.paragraph_format.space_after = Pt(4)
            rb = p_badge.add_run(f"Evidence Grade: {st.get('evidence_grade', 'Unverified')}  •  Pillar: {st.get('pillar', 'Heritage')}")
            rb.font.name = "Calibri"
            rb.font.size = Pt(9.5)
            rb.font.bold = True
            rb.font.color.rgb = forest_rgb

            p_body = doc.add_paragraph()
            p_body.paragraph_format.space_after = Pt(4)
            r_b = p_body.add_run(st.get("story", ""))
            r_b.font.name = "Georgia"
            r_b.font.size = Pt(10)
            r_b.font.color.rgb = dark_rgb

            p_vf = doc.add_paragraph()
            p_vf.paragraph_format.space_after = Pt(2)
            r_vfl = p_vf.add_run("Verified Facts & Citation: ")
            r_vfl.font.name = "Calibri"
            r_vfl.font.size = Pt(9.5)
            r_vfl.font.bold = True
            r_vfl.font.color.rgb = navy_rgb
            r_vft = p_vf.add_run(f"{st.get('verified_facts', '')} [{st.get('citation', 'Citation pending')}]")
            r_vft.font.name = "Calibri"
            r_vft.font.size = Pt(9.5)
            r_vft.font.color.rgb = dark_rgb

            if st.get("family_lore"):
                p_fl = doc.add_paragraph()
                p_fl.paragraph_format.space_after = Pt(2)
                r_fll = p_fl.add_run("Family Lore (Unverified Tradition): ")
                r_fll.font.name = "Calibri"
                r_fll.font.size = Pt(9.5)
                r_fll.font.bold = True
                r_fll.font.color.rgb = gold_rgb
                r_flt = p_fl.add_run(st["family_lore"])
                r_flt.font.name = "Calibri"
                r_flt.font.size = Pt(9.5)
                r_flt.font.italic = True
                r_flt.font.color.rgb = muted_rgb

            prompts = st.get("discussion_prompts") or []
            if prompts:
                p_pr = doc.add_paragraph()
                p_pr.paragraph_format.space_after = Pt(6)
                r_prl = p_pr.add_run("Dinner-Table Questions for Kids: ")
                r_prl.font.name = "Calibri"
                r_prl.font.size = Pt(9.5)
                r_prl.font.bold = True
                r_prl.font.color.rgb = forest_rgb
                r_prt = p_pr.add_run("  •  ".join(prompts))
                r_prt.font.name = "Calibri"
                r_prt.font.size = Pt(9.5)
                r_prt.font.color.rgb = dark_rgb

    # ---------------- FINAL SECTION: QUARTERLY DIGEST & REUNION CHECKLIST ----------------
    doc.add_page_break()
    h_dig = doc.add_paragraph()
    h_dig.paragraph_format.space_after = Pt(6)
    r_dig = h_dig.add_run("Quarterly Extended-Family Digest Template")
    r_dig.font.name = "Georgia"
    r_dig.font.size = Pt(16)
    r_dig.font.bold = True
    r_dig.font.color.rgb = navy_rgb

    quarter = (as_of.month - 1) // 3 + 1
    digest_sections = [
        ("Subject Line", f"{family_name} Dispatch — Q{quarter} {as_of.year}: Milestones, Stories & Next Gathering"),
        ("1. Opening Note", "A 3-sentence warm greeting from the branch hosting this quarter's note, naming one thing our family is grateful for."),
        ("2. Family Milestones & Announcements", "• Births, graduations, new jobs, moves, and honors across every branch (ask each branch for 2 bullets a week before sending)."),
        ("3. Ancestor Spotlight ('On This Day')", "Paste one short verified ancestor story from this quarter's calendar anniversaries (keep verified facts separate from lore)."),
        ("4. Upcoming Birthdays & Anniversaries", f"List the next 90 days from the Annual Family Calendar ({len(cal_events)} total events tracked) so cousins remember to text or send a card."),
        ("5. Cousin Check-In Prompt", "One easy question everyone can reply-all to (e.g., 'What book, hike, or project are you tackling this season?')."),
        ("6. Next Reunion Save-the-Date", f"Target: {reunion.get('date', 'TBD')}  |  Location: {reunion.get('location', 'Rotating host branch')}  |  Host: {reunion.get('host', 'TBD')}"),
    ]
    for title, body in digest_sections:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4)
        r1 = p.add_run(f"{title}: ")
        r1.font.name = "Calibri"
        r1.font.size = Pt(10)
        r1.font.bold = True
        r1.font.color.rgb = navy_rgb
        r2 = p.add_run(body)
        r2.font.name = "Calibri"
        r2.font.size = Pt(10)
        r2.font.color.rgb = dark_rgb

    h_reu = doc.add_paragraph()
    h_reu.paragraph_format.space_before = Pt(12)
    h_reu.paragraph_format.space_after = Pt(4)
    r_reu = h_reu.add_run("Family Reunion Planning Checklist")
    r_reu.font.name = "Georgia"
    r_reu.font.size = Pt(14)
    r_reu.font.bold = True
    r_reu.font.color.rgb = forest_rgb

    checklist = [
        ("6 Months Out", "Pick dates and host city; send Save-the-Date to every branch; reserve group lodging or picnic shelter."),
        ("3 Months Out", "Confirm headcount; assign one coordinator per branch; plan one shared outdoor activity and one elder-interview session."),
        ("1 Month Out", "Share weekend schedule, meal assignments, and an updated copy of the Family Charter (redact living kin private info if printing extras)."),
        ("Week Of", "Print nametags with branch + generation line (helps younger cousins connect); pack audio recorder for 10-minute elder interviews."),
        ("After Reunion", "Send a 1-page photo recap within 10 days, update Last Contact Dates in the workbook, and name the next reunion host."),
    ]
    for phase, task in checklist:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(3)
        r1 = p.add_run(f"[ ] {phase}: ")
        r1.font.name = "Calibri"
        r1.font.size = Pt(10)
        r1.font.bold = True
        r1.font.color.rgb = navy_rgb
        r2 = p.add_run(task)
        r2.font.name = "Calibri"
        r2.font.size = Pt(10)
        r2.font.color.rgb = dark_rgb

    doc.save(docx_path)

    md_lines: List[str] = [
        f"# {family_name} — Family Charter & Ancestor Story Book",
        "",
        f"> *“{motto}”*",
        "",
        f"**Mission:** {mission}",
        "",
        "## Core Pillars & Shared Standards",
        "",
        "| Pillar | Core Standard | Weekly Practice | Annual Tradition |",
        "|---|---|---|---|",
    ]
    for pil in pillars:
        md_lines.append(
            f"| **{pil.get('pillar', '')}** | {pil.get('standard', '')} | "
            f"{pil.get('weekly_practice', '')} | {pil.get('annual_tradition', '')} |"
        )
    md_lines.extend(["", "## Living Ancestor Stories (“On This Day in Our Family”)", ""])
    if not stories:
        md_lines.append("_No ancestor stories added yet. Start with one verified ancestor record and a calendar anniversary._")
    else:
        for st in stories:
            md_lines.extend([
                f"### {st.get('calendar_date', 'Milestone')} — {st.get('ancestor_name', 'Ancestor')} ({st.get('generation_label', '')})",
                f"- **Evidence Grade:** {st.get('evidence_grade', 'Unverified')} | **Pillar:** {st.get('pillar', 'Heritage')}",
                "",
                st.get("story", ""),
                "",
                f"- **Verified Facts:** {st.get('verified_facts', '')} *(Source: {st.get('citation', 'Pending')})*",
            ])
            if st.get("family_lore"):
                md_lines.append(f"- **Family Lore (Unverified Tradition):** {st['family_lore']}")
            if st.get("discussion_prompts"):
                md_lines.append("- **Dinner-Table Prompts:** " + " / ".join(st["discussion_prompts"]))
            md_lines.append("")

    md_lines.extend([
        "## Quarterly Extended-Family Digest Template",
        "",
    ])
    for title, body in digest_sections:
        md_lines.append(f"- **{title}:** {body}")
    md_lines.extend(["", "## Family Reunion Planning Checklist", ""])
    for phase, task in checklist:
        md_lines.append(f"- [ ] **{phase}:** {task}")
    md_lines.append("")

    md_path.write_text("\n".join(md_lines), encoding="utf-8")


# ---------------------------------------------------------------------------
# Deliverable 3: Importable RFC 5545 Family Heritage Calendar (.ics)
# ---------------------------------------------------------------------------
def _ics_escape(text: str) -> str:
    return (
        text.replace("\\", "\\\\")
        .replace(";", "\\;")
        .replace(",", "\\,")
        .replace("\r\n", "\\n")
        .replace("\n", "\\n")
    )


def _ics_fold(line: str) -> str:
    """Fold lines longer than 75 octets per RFC 5545 Section 3.1."""
    encoded = line.encode("utf-8")
    if len(encoded) <= 75:
        return line
    out: List[str] = []
    cur = ""
    limit = 75
    for ch in line:
        if len((cur + ch).encode("utf-8")) > limit:
            out.append(cur)
            cur = " " + ch
            limit = 75
        else:
            cur += ch
    if cur:
        out.append(cur)
    return "\r\n".join(out)


def build_ics_calendar(data: Dict[str, Any], ics_path: Path, as_of: date) -> int:
    family_name = data["family_name"]
    slug = slugify(family_name)
    dtstamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")

    lines = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//Family Culture & Heritage Steward//EN",
        "CALSCALE:GREGORIAN",
        "METHOD:PUBLISH",
        f"X-WR-CALNAME:{_ics_escape(family_name)} Heritage Calendar",
    ]

    event_count = 0
    for idx, ev in enumerate(data["calendar_events"], start=1):
        try:
            m = int(ev.get("month") or 0)
            d = int(ev.get("day") or 0)
            if not (1 <= m <= 12 and 1 <= d <= 31):
                continue
            start_year = as_of.year
            if m == 2 and d == 29 and not (start_year % 4 == 0 and (start_year % 100 != 0 or start_year % 400 == 0)):
                d = 28
            dtstart = date(start_year, m, d).strftime("%Y%m%d")
        except ValueError:
            continue

        ev_type = ev.get("type", "Family Event")
        title = ev.get("title", "Family Milestone")
        origin = ev.get("year_origin", "")
        prompt = ev.get("prompt", "")
        desc_parts = [f"Category: {ev_type}"]
        if origin:
            desc_parts.append(f"Origin Year: {origin}")
        if prompt:
            desc_parts.append(f"Tradition / Prompt: {prompt}")
        description = " | ".join(desc_parts)

        lines.extend([
            "BEGIN:VEVENT",
            f"UID:{slug}-{idx:04d}-{m:02d}{d:02d}@family-heritage-steward",
            f"DTSTAMP:{dtstamp}",
            f"DTSTART;VALUE=DATE:{dtstart}",
            "RRULE:FREQ=YEARLY",
            f"SUMMARY:{_ics_escape(title)}",
            f"DESCRIPTION:{_ics_escape(description)}",
            f"CATEGORIES:{_ics_escape(ev_type)}",
            "TRANSP:TRANSPARENT",
            "END:VEVENT",
        ])
        event_count += 1

    lines.append("END:VCALENDAR")
    folded = "\r\n".join(_ics_fold(ln) for ln in lines) + "\r\n"
    ics_path.write_bytes(folded.encode("utf-8"))
    return event_count


# ---------------------------------------------------------------------------
# Deliverable 4: JSON Summary
# ---------------------------------------------------------------------------
def build_summary(
    data: Dict[str, Any],
    as_of: date,
    outputs: Dict[str, str],
    ics_events: int,
    summary_path: Path,
) -> Dict[str, Any]:
    grade_counts = {"Proven": 0, "Probable": 0, "Unverified": 0, "Disproved": 0}
    max_gen = 0
    for item in data["lineage"]:
        g = item.get("grade", "Unverified")
        grade_counts[g] = grade_counts.get(g, 0) + 1
        max_gen = max(max_gen, int(item.get("generation") or 0))

    outreach = {"CURRENT": 0, "DUE SOON": 0, "OVERDUE": 0}
    overdue_names: List[str] = []
    for kin in data["cousins"]:
        last_dt = parse_iso_date(kin.get("last_contact"))
        cadence = int(kin.get("cadence_days") or 90)
        if last_dt is None:
            st = "OVERDUE"
        else:
            delta = max(0, (as_of - last_dt).days)
            if delta > cadence:
                st = "OVERDUE"
            elif delta >= cadence * 0.8:
                st = "DUE SOON"
            else:
                st = "CURRENT"
        outreach[st] += 1
        if st == "OVERDUE":
            overdue_names.append(kin.get("name", "Unknown"))

    total_lin = len(data["lineage"])
    total_kin = len(data["cousins"])
    summary = {
        "family_name": data["family_name"],
        "as_of_date": as_of.isoformat(),
        "lineage_summary": {
            "total_entries": total_lin,
            "generations_covered": max_gen,
            "grades": grade_counts,
            "verification_rate": round((grade_counts["Proven"] + grade_counts["Probable"]) / total_lin, 4) if total_lin else 0.0,
        },
        "cousin_network_summary": {
            "total_living_kin": total_kin,
            "outreach_status": outreach,
            "health_score": round(outreach["CURRENT"] / total_kin, 4) if total_kin else 1.0,
            "overdue_contacts": overdue_names,
        },
        "culture_summary": {
            "pillars_defined": len(data["pillars"]),
            "ancestor_stories": len(data["stories"]),
            "calendar_events": len(data["calendar_events"]),
            "ics_events_exported": ics_events,
        },
        "outputs": outputs,
    }
    summary_path.write_text(json.dumps(summary, indent=2), encoding="utf-8")
    return summary


# ---------------------------------------------------------------------------
# Main CLI
# ---------------------------------------------------------------------------
def main() -> int:
    parser = argparse.ArgumentParser(description="Family Culture & Heritage Steward Engine")
    parser.add_argument("--family-name", required=True, help="Family display name (e.g., 'Mercer Family')")
    parser.add_argument("--gedcom", type=Path, default=None, help="Optional path to GEDCOM (.ged) file")
    parser.add_argument("--family-json", type=Path, default=None, help="Optional path to structured family JSON")
    parser.add_argument("--family-csv", type=Path, default=None, help="Optional path to living kin CSV")
    parser.add_argument("--outdir", type=Path, required=True, help="Output directory for deliverables")
    parser.add_argument("--as-of", type=str, default=None, help="Reference date YYYY-MM-DD (default: today)")
    args = parser.parse_args()

    if not args.gedcom and not args.family_json and not args.family_csv:
        parser.error("Provide at least one of --gedcom, --family-json, or --family-csv.")

    as_of = parse_iso_date(args.as_of) if args.as_of else date.today()
    if as_of is None:
        parser.error(f"Invalid --as-of date: {args.as_of}")

    args.outdir.mkdir(parents=True, exist_ok=True)
    slug = slugify(args.family_name)

    data = merge_family_data(args.family_name, args.gedcom, args.family_json, args.family_csv)

    xlsx_path = args.outdir / f"{slug}_family_steward.xlsx"
    docx_path = args.outdir / f"{slug}_family_charter_and_stories.docx"
    md_path = args.outdir / f"{slug}_family_charter_and_stories.md"
    ics_path = args.outdir / f"{slug}_family_heritage.ics"
    summary_path = args.outdir / f"{slug}_summary.json"

    build_workbook(data, xlsx_path, as_of)
    build_charter_and_stories(data, docx_path, md_path, as_of)
    ics_count = build_ics_calendar(data, ics_path, as_of)

    outputs = {
        "workbook_xlsx": str(xlsx_path),
        "charter_docx": str(docx_path),
        "charter_md": str(md_path),
        "calendar_ics": str(ics_path),
        "summary_json": str(summary_path),
    }
    summary = build_summary(data, as_of, outputs, ics_count, summary_path)

    print(json.dumps(summary, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
