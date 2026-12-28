#!/usr/bin/env python3
"""
Family Culture & Heritage Steward Engine
========================================
Clean-room CLI tool that turns a family's GEDCOM (.ged) and/or structured JSON/CSV
into a set of private family materials:
  1. Live-formula Excel workbook (<slug>_family_steward.xlsx)
  2. Printable Family Charter & Ancestor Story Book (<slug>_family_charter_and_stories.docx + .md)
  3. Importable RFC 5545 annual calendar (<slug>_family_heritage.ics)
  4. Machine-readable summary (<slug>_summary.json)
  5. Family practice worksheet (<slug>_family_practices.md) and optional portable archive

Zero hardcoded family data. 100% generic and brand-neutral.
"""

from __future__ import annotations

import argparse
import os
import csv
import json
import re
import shutil
import sys
from datetime import date, datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

if __package__:
    from . import family_practices
else:
    import family_practices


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
    "COMPLETED": ("E6F4EA", "1E4620"),
    "REVIEW": ("FCE8E6", "8C1D18"),
    "ACTIVE": ("FEF7E0", "7A4F01"),
    "UPCOMING": ("E8EEF5", "1B365D"),
}

VALID_LEGACY_MODELS = ("alliance_house", "patrilineal", "blended")

DEFAULT_RITE_MILESTONES: List[Tuple[int, str, str]] = [
    (7, "First Responsibility", "Personal Scripture/canon starter, first household duty, one-on-one parent date."),
    (12, "Threshold of Young Adulthood", "Parent-child challenge trip, written letter of blessing & charge, keepsake, first Pace Check."),
    (16, "Stewardship, Public Voice & Marriage Discernment", "Real ownership over a budget/project/trip segment, formal dinner & 2-minute Family Toast, plainspoken spouse-vetting standards, Pace Check."),
    (18, "Adult Council, Primary Sources & Household Readiness", "Seat at the adult family table, civic/primary-source literacy, Collapse Ledger briefing, household stewardship readiness, Pace Check."),
    (21, "Adult Council, Archive Handoff & Courtship Readiness", "Voice in annual family giving & Charter review, full Portable Archive & sealed letters handoff, pre-marriage & in-law alliance standards."),
    (25, "Pace Check — Allied Household Launch", "Self-directed historical comparison brief + family-formation stewardship review (launching strong without entitlement, honoring new household leadership)."),
    (30, "Pace Check — Generational Stewardship", "Stewardship review: what you are building, mentoring, and handing on across allied households and cousins."),
]


def get_rite_milestones(legacy_model: str) -> List[Tuple[int, str, str]]:
    """Return age-tiered rites tailored to legacy_model (alliance_house | patrilineal | blended)."""
    if legacy_model == "alliance_house":
        return [
            (7, "First Responsibility", "Personal Scripture/canon starter, first household duty, standing one-on-one parent date."),
            (12, "Threshold of Young Adulthood", "Parent-child challenge trip setting a high lifelong floor for devotion and strength, written letter of blessing & charge, keepsake, first Pace Check."),
            (16, "Stewardship, Public Voice & Spouse-Vetting Standards", "Real ownership over a budget/project/trip segment, formal dinner & 2-minute Family Toast, plainspoken marriage-discernment criteria, Pace Check."),
            (18, "Adult Council, Primary Sources & Household Readiness", "Seat at the adult family table, civic/primary-source literacy, Collapse Ledger briefing, household & marriage discernment seminar, Pace Check."),
            (21, "Adult Council, Archive Handoff & Alliance Readiness", "Voice in annual family giving & Charter review, full Portable Archive & sealed letters handoff, preparation to build an allied household."),
            (25, "Pace Check — Allied Household Launch & Stewardship", "Self-directed historical comparison brief + launching or strengthening a new family formation (patrimony over entitlement, welcoming in-laws as allies)."),
            (30, "Pace Check — Multi-Surname Clan Stewardship", "Stewardship review: uniting cousins across allied surnames, contributing to the Annual House Book, and mentoring the next generation."),
        ]
    return list(DEFAULT_RITE_MILESTONES)

# ---------------------------------------------------------------------------
# v7: Order of Authority, Restraint & Duty, Beyond the Household
# All v7 inputs are optional family JSON fields; missing fields fall back to
# plain open prompts so existing inputs keep running unchanged.
# ---------------------------------------------------------------------------
V7_AUTHORITY_PROMPT = "(Name the highest authority this family answers to.)"
V7_DEFAULT_CONFLICT_ORDER: List[str] = [
    "The family's highest authority and standard",
    "Duty to family, neighbors, and country",
    "Work, wealth, and enterprise, which serve the first two",
]
V7_DRIFT_QUESTION = (
    "Where this year did comfort, status, or capability overrule the family's highest standard?"
)
V7_DRIFT_ANSWER_PROMPT = "(Answer together at the annual Drift Audit.)"

DEFAULT_RITE_RESTRAINT_AND_DUTY: Dict[int, str] = {
    7: "Keep a small promise and finish one household duty.",
    12: "Keep a promise that costs something.",
    16: "Take on a real service or civic duty alongside the achievement.",
    18: "Accept the duty that comes with adult responsibility, and name one advantage you would refuse if it broke the family's highest standard.",
    21: "Receive what is handed over together with the duty attached to it, and say where you would refuse an advantage that breaks the family's standard.",
    25: "Build and serve a new household without entitlement, and honor that household's own leadership.",
    30: "Keep the duty that comes with what you steward, and mentor the next generation.",
}
RITE_RESTRAINT_FALLBACK = "(Name the restraint and duty that belong with this rite.)"

DEFAULT_MARRIAGE_RESTRAINT_AND_DUTY: List[str] = [
    "Look first at faith and character under pressure.",
    "Then at loyalty and willingness to serve family and community.",
    "Then at the ability to work and build. Credentials or income alone do not qualify.",
    "Welcome a spouse who meets this standard as an ally who leads their own household.",
]

V7_PURPOSE_PROMPT = "(State the purpose of this holding.)"
V7_STEWARD_PROMPT = "(Name the prepared steward.)"
V7_BEYOND_CHURCH_PROMPT = "(Name the church, civic body, or service commitment this household belongs to.)"
V7_BEYOND_FAMILIES_PROMPT = "(Name the other families this household serves alongside.)"
V7_BEYOND_SERVICE_PROMPT = "(Name one shared service commitment, if any.)"
V7_BEYOND_PRIVACY_NOTE = "Local and private. Keep this section inside the household archive and do not publish it."


def _as_text_list(value: Any) -> List[str]:
    if value is None:
        return []
    if isinstance(value, str):
        return [value.strip()] if value.strip() else []
    if isinstance(value, (list, tuple)):
        return [str(v).strip() for v in value if str(v).strip()]
    return [str(value).strip()]


def get_order_of_authority(data: Dict[str, Any]) -> Dict[str, Any]:
    """Return the family's order-of-authority statement (v7), with open-prompt defaults."""
    cfg = data.get("order_of_authority") or {}
    if isinstance(cfg, str):
        cfg = {"statement": cfg}
    if not isinstance(cfg, dict):
        cfg = {}
    highest = str(cfg.get("highest_authority") or "").strip() or V7_AUTHORITY_PROMPT
    order = _as_text_list(cfg.get("order") or cfg.get("conflict_order"))
    if not order:
        order = list(V7_DEFAULT_CONFLICT_ORDER)
    statement = str(cfg.get("statement") or "").strip()
    if not statement:
        numbered = "; ".join(f"{i}. {item}" for i, item in enumerate(order, start=1))
        statement = f"This family answers to: {highest}. When priorities conflict, the order is: {numbered}."
    return {"highest_authority": highest, "order": order, "statement": statement}


def get_rite_restraint(data: Dict[str, Any], age: int) -> str:
    """Return the restraint-and-duty element for a rite age (v7)."""
    custom = data.get("rite_restraint_and_duty") or {}
    if isinstance(custom, list):
        for item in custom:
            if isinstance(item, dict):
                try:
                    if int(item.get("age") or 0) == int(age) and item.get("restraint_and_duty"):
                        return str(item["restraint_and_duty"]).strip()
                except (TypeError, ValueError):
                    continue
    elif isinstance(custom, dict):
        val = custom.get(str(age), custom.get(age))
        if isinstance(val, dict):
            val = val.get("restraint_and_duty")
        if val:
            return str(val).strip()
    return DEFAULT_RITE_RESTRAINT_AND_DUTY.get(int(age), RITE_RESTRAINT_FALLBACK)


def get_marriage_restraint(data: Dict[str, Any]) -> List[str]:
    """Return the restraint-and-duty order used in the marriage standards (v7)."""
    custom = _as_text_list(data.get("marriage_restraint_and_duty"))
    if not custom:
        mfs = data.get("marriage_and_formation_standards") or {}
        if isinstance(mfs, dict):
            custom = _as_text_list(mfs.get("restraint_and_duty"))
    return custom or list(DEFAULT_MARRIAGE_RESTRAINT_AND_DUTY)


def get_drift_authority_answer(data: Dict[str, Any]) -> str:
    drift = data.get("drift_audit") or {}
    ans = str(drift.get("highest_standard_overruled") or "").strip() if isinstance(drift, dict) else ""
    return ans or V7_DRIFT_ANSWER_PROMPT


def get_beyond_household(data: Dict[str, Any]) -> Dict[str, str]:
    """Return the local, private 'Beyond the Household' House Book section (v7)."""
    cfg = data.get("beyond_the_household") or {}
    if isinstance(cfg, str):
        cfg = {"church_civic_or_service": cfg}
    if not isinstance(cfg, dict):
        cfg = {}
    church = "; ".join(_as_text_list(cfg.get("church_civic_or_service") or cfg.get("church"))) or V7_BEYOND_CHURCH_PROMPT
    families = "; ".join(_as_text_list(cfg.get("families_served_alongside"))) or V7_BEYOND_FAMILIES_PROMPT
    shared = "; ".join(_as_text_list(cfg.get("shared_service_commitment"))) or V7_BEYOND_SERVICE_PROMPT
    note = str(cfg.get("privacy_note") or "").strip() or V7_BEYOND_PRIVACY_NOTE
    return {
        "church_civic_or_service": church,
        "families_served_alongside": families,
        "shared_service_commitment": shared,
        "privacy_note": note,
    }

# ---------------------------------------------------------------------------
# v8: Die Well (optional)
# A modest, optional addition. Death is certain; dying can be a last act of
# service and example. Living well now leads into dying well, and the wish to
# die well leads back to living well. Missing fields fall back to open prompts,
# so existing inputs keep running unchanged. Location pointers only: no legal
# or medical advice, and no document contents are stored.
# ---------------------------------------------------------------------------
V8_DIE_WELL_INTRO = (
    "Death is certain. How a person dies can be a last act of service and an example for those who come after. "
    "Living well now leads into dying well, and the wish to die well leads back to living well. "
    "Each family fills this in under its own faith or highest standard."
)
V8_DIE_WELL_FIELDS: List[Tuple[str, str, str]] = [
    ("living_well_now", "Living Well Now, in Light of Death",
     "(Write how living well now, under the family's faith or highest standard, prepares this household to die well.)"),
    ("spiritual_preparation", "Spiritual Preparation",
     "(Describe the spiritual preparation this household wants at the end of life, in the words of its own faith or highest standard.)"),
    ("reconciling_relationships", "Reconciling Relationships",
     "(Name any relationship to reconcile, or any forgiveness to ask for or give, while there is still time.)"),
    ("preparing_heirs_and_handoff", "Preparing Heirs and the Handoff to the Next Steward",
     "(Name who will carry the stewardship next, and how they are being prepared for the handoff of the archive, the standards, and the household.)"),
    ("funeral_or_memorial_wishes", "Funeral or Memorial Wishes",
     "(Write wishes for a funeral or memorial that tells what this person stood for.)"),
    ("end_of_life_documents_location", "Where End-of-Life Documents Are Kept",
     "(Record only where the end-of-life documents are kept, not their contents.)"),
]
V8_DIE_WELL_REVIEW_PROMPT = (
    "(Review once a year at an existing gathering, such as the annual Charter Renewal or the Co-Steward Retreat. No new recurring slot is needed.)"
)
V8_DIE_WELL_NOTE = (
    "Private household planning notes only. This is not legal, medical, or estate-planning advice. "
    "Record where documents are kept, never their contents, and work out the documents themselves privately with qualified professionals."
)
V8_DIE_WELL_CHARTER_LINE = (
    "Death is certain, and how we die can be a last act of service and an example to those who come after us. "
    "We live well now so that we may die well, and the wish to die well keeps us living well. "
    "Each of us may privately record our preparation, the relationships we want to reconcile, the handoff to the next steward, "
    "and wishes for a funeral or memorial that tells what we stood for (see rituals/die_well.md in the portable archive)."
)


def get_die_well(data: Dict[str, Any]) -> Dict[str, str]:
    """Return the optional 'Die Well' content (v8), with open-prompt defaults."""
    cfg = data.get("die_well") or {}
    if isinstance(cfg, str):
        cfg = {"intro": cfg}
    if not isinstance(cfg, dict):
        cfg = {}
    out: Dict[str, str] = {"intro": str(cfg.get("intro") or "").strip() or V8_DIE_WELL_INTRO}
    for key, _label, prompt in V8_DIE_WELL_FIELDS:
        out[key] = "; ".join(_as_text_list(cfg.get(key))) or prompt
    out["review_rhythm"] = str(cfg.get("review_rhythm") or "").strip() or V8_DIE_WELL_REVIEW_PROMPT
    out["note"] = str(cfg.get("note") or "").strip() or V8_DIE_WELL_NOTE
    out["charter_line"] = str(cfg.get("charter_line") or "").strip() or V8_DIE_WELL_CHARTER_LINE
    return out


MONTH_MAP = {
    "JAN": 1, "FEB": 2, "MAR": 3, "APR": 4, "MAY": 5, "JUN": 6,
    "JUL": 7, "AUG": 8, "SEP": 9, "OCT": 10, "NOV": 11, "DEC": 12,
}

MONTH_NAMES = [
    "", "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December",
]


# ---------------------------------------------------------------------------
# v9: What Our History Gives the Next Generation (optional guide)
# Turns verified ancestor stories and recorded hard seasons into usable help
# for children and grandchildren: what the record shows, the lesson, a practice
# to carry on, the life stage where it helps, and a question or resource.
# Optional family JSON field "history_lessons". Without it, the guide is built
# from the existing stories and Collapse Ledger, and anything the family has
# not written is left as an open prompt. Nothing is invented.
# ---------------------------------------------------------------------------
V9_LESSON_PROMPT = "(Write the lesson this gives the next generation, using only what the record shows.)"
V9_PRACTICE_PROMPT = "(Name one practice to carry on, using an existing family gathering. No new weeknight slots.)"
V9_STAGE_PROMPT = "(Name the life stage when a child or grandchild can use this.)"
V9_QUESTION_PROMPT = "(Write one question, or name one resource, a child or grandchild can use.)"
V9_RECORD_PROMPT = "(Summarize only what the verified record shows.)"
V9_HISTORY_INTRO = (
    "Ancestry is the source. This guide turns what the family history shows into practical help "
    "for the next generation: for each verified ancestor or recorded hard season, what the record shows, "
    "the lesson, a practice to carry on, the life stage where it helps most, and a question or resource "
    "a child or grandchild can use. Evidence grades are copied from the family's records and are not changed here. "
    "Open prompts are left blank on purpose until the family fills them in."
)
V9_HISTORY_USE = (
    "Use this guide at gatherings the family already keeps, such as a weekly family meal, an annual heritage moment, "
    "or a rite of passage. Pick the entries for the life stage a child is entering. No new recurring slot is needed."
)


def _v9_text(value: Any) -> str:
    if isinstance(value, (list, tuple)):
        return " / ".join(str(v).strip() for v in value if str(v).strip())
    return str(value or "").strip()


def get_history_lessons(data: Dict[str, Any]) -> Dict[str, Any]:
    """Return the optional v9 guide content, auto-built from stories and the Collapse Ledger when absent."""
    cfg = data.get("history_lessons") or {}
    if isinstance(cfg, list):
        cfg = {"entries": cfg}
    if not isinstance(cfg, dict):
        cfg = {}
    raw_entries = cfg.get("entries")
    auto = not raw_entries
    entries: List[Dict[str, str]] = []
    if auto:
        for st in data.get("stories") or []:
            if not isinstance(st, dict):
                continue
            prompts = st.get("discussion_prompts") or []
            entries.append({
                "source": _v9_text(st.get("ancestor_name")) or "Ancestor",
                "source_kind": "Ancestor story",
                "when": _v9_text(st.get("calendar_date")),
                "evidence_grade": _v9_text(st.get("evidence_grade")) or "Unverified",
                "pillar": _v9_text(st.get("pillar")),
                "what_the_record_shows": _v9_text(st.get("verified_facts")),
                "citation": _v9_text(st.get("citation")),
                "evidence_note": ("Family lore (unverified) — " + _v9_text(st["family_lore"])) if st.get("family_lore") else "",
                "lesson": "",
                "practice": "",
                "life_stage": "",
                "question_or_resource": _v9_text(prompts),
            })
        for c in data.get("collapse_ledger") or []:
            if not isinstance(c, dict):
                continue
            record = " ".join(x for x in (_v9_text(c.get("context")), _v9_text(c.get("decision_before_outcome"))) if x)
            entries.append({
                "source": _v9_text(c.get("title")) or "Hard season",
                "source_kind": "Hard season (Collapse Ledger)",
                "when": _v9_text(c.get("year")),
                "evidence_grade": "Household record",
                "pillar": "",
                "what_the_record_shows": record,
                "citation": "",
                "evidence_note": "",
                "lesson": _v9_text(c.get("lesson")),
                "practice": "",
                "life_stage": "",
                "question_or_resource": "",
            })
    else:
        for e in raw_entries:
            if isinstance(e, str):
                e = {"source": e}
            if not isinstance(e, dict):
                continue
            entries.append({
                "source": _v9_text(e.get("source")) or "Source",
                "source_kind": _v9_text(e.get("source_kind")),
                "when": _v9_text(e.get("when")),
                "evidence_grade": _v9_text(e.get("evidence_grade")),
                "pillar": _v9_text(e.get("pillar")),
                "what_the_record_shows": _v9_text(e.get("what_the_record_shows")),
                "citation": _v9_text(e.get("citation")),
                "evidence_note": _v9_text(e.get("evidence_note")),
                "lesson": _v9_text(e.get("lesson")),
                "practice": _v9_text(e.get("practice")),
                "life_stage": _v9_text(e.get("life_stage")),
                "question_or_resource": _v9_text(e.get("question_or_resource")),
            })
    for e in entries:
        e["what_the_record_shows"] = e["what_the_record_shows"] or V9_RECORD_PROMPT
        e["lesson"] = e["lesson"] or V9_LESSON_PROMPT
        e["practice"] = e["practice"] or V9_PRACTICE_PROMPT
        e["life_stage"] = e["life_stage"] or V9_STAGE_PROMPT
        e["question_or_resource"] = e["question_or_resource"] or V9_QUESTION_PROMPT
    stages: List[str] = []
    for s in _as_text_list(cfg.get("life_stages")):
        if s not in stages:
            stages.append(s)
    for e in entries:
        if e["life_stage"] == V9_STAGE_PROMPT:
            continue
        for part in (x.strip() for x in e["life_stage"].split(";")):
            if part and part not in stages:
                stages.append(part)
    return {
        "title": _v9_text(cfg.get("title")) or "What Our History Gives the Next Generation",
        "intro": _v9_text(cfg.get("intro")) or V9_HISTORY_INTRO,
        "how_to_use": _v9_text(cfg.get("how_to_use")) or V9_HISTORY_USE,
        "entries": entries,
        "life_stages": stages,
        "auto": auto,
        "lead_heading": _v9_text(cfg.get("lead_heading")),
        "lead": [str(v).strip() for v in cfg.get("lead")] if isinstance(cfg.get("lead"), list) else _as_text_list(cfg.get("lead")),
    }


def _v9_stage_matches(stage: str, entry_stage: str) -> bool:
    parts = [p.strip() for p in entry_stage.split(";")]
    return stage in parts or stage == entry_stage


def history_lessons_markdown(data: Dict[str, Any]) -> str:
    family_name = data["family_name"]
    g = get_history_lessons(data)
    lines = [
        f"# {family_name} — {g['title']}",
        "",
        f"*{g['intro']}*",
        "",
    ]
    if g["lead"]:
        lines.extend([f"## {g['lead_heading'] or 'Lessons by Life Stage'}", ""])
        lines.extend(g["lead"])
        lines.append("")
    # v15 polish: the forward-looking plan follows the life-stage table, or opens the guide when there is none.
    lines.extend(forward_plan_lines(data))
    lines.extend([
        "## How to Use This Guide",
        "",
        g["how_to_use"],
        "",
    ])
    if data.get("family_practices"):
        lines.extend(["## Practices to try together", ""])
        for item in data["family_practices"]:
            lines.append(f"- **{item.get('pillar') or 'Family practice'}** · {item['practice']}")
            if item.get("teach_back"):
                lines.append(f"  - Let the learner lead — {item['teach_back']}")
        lines.extend(["", "See family_practices.md in this folder for the household plans and dated notes.", ""])
    if not g["entries"]:
        lines.extend([
            "_No ancestor stories or hard seasons are recorded yet. Start with a memory labeled as such, or tell the next generation why you chose a new practice._",
            "",
        ])
        return "\n".join(lines)
    lines.extend(["## Lessons by Source", ""])
    for i, e in enumerate(g["entries"], start=1):
        head = f"### {i}. {e['source']}"
        if e["when"]:
            head += f" ({e['when']})"
        lines.append(head)
        meta = []
        if e["source_kind"]:
            meta.append(f"**Source type:** {e['source_kind']}")
        if e["evidence_grade"]:
            meta.append(f"**Evidence grade:** {e['evidence_grade']}")
        if e["pillar"]:
            meta.append(f"**Pillar:** {e['pillar']}")
        if meta:
            lines.append("- " + " | ".join(meta))
        lines.append(f"- **What the record shows:** {e['what_the_record_shows']}")
        if e["citation"]:
            lines.append(f"- **Source:** {e['citation']}")
        if e["evidence_note"]:
            lines.append(f"- **Evidence note:** {e['evidence_note']}")
        lines.append(f"- **Lesson for the next generation:** {e['lesson']}")
        lines.append(f"- **Practice to carry on:** {e['practice']}")
        lines.append(f"- **Life stage:** {e['life_stage']}")
        lines.append(f"- **Question or resource:** {e['question_or_resource']}")
        lines.append("")
    if g["life_stages"]:
        lines.extend(["## By Life Stage", ""])
        for stage in g["life_stages"]:
            lines.append(f"### {stage}")
            hits = [e for e in g["entries"] if _v9_stage_matches(stage, e["life_stage"])]
            if not hits:
                lines.append("- (No entry is assigned to this stage yet.)")
            for e in hits:
                lines.append(f"- **{e['source']}:** {e['lesson']} *Practice:* {e['practice']}")
            lines.append("")
    unassigned = [e for e in g["entries"] if e["life_stage"] == V9_STAGE_PROMPT]
    if unassigned:
        lines.extend(["### Not yet assigned to a life stage", ""])
        lines.extend(f"- {e['source']}" for e in unassigned)
        lines.append("")
    lines.extend([
        "## Guardrail",
        "",
        "Tell each lesson with its evidence grade. Do not present an Unverified, Probable, or Disproved link as proven, and do not pass family lore on as fact.",
        "",
    ])
    return "\n".join(lines)


def _v12_flush_table(doc: Any, rows: List[List[str]]) -> None:
    """Render collected markdown table rows as a Word table (v12, only used when a table is present)."""
    table = doc.add_table(rows=len(rows), cols=max(len(r) for r in rows))
    table.style = "Table Grid"
    for ri, r in enumerate(rows):
        for ci, c in enumerate(r):
            cell = table.cell(ri, ci)
            cell.text = ""
            for idx, part in enumerate(c.split("**")):
                if part:
                    run = cell.paragraphs[0].add_run(part)
                    run.bold = idx % 2 == 1 or ri == 0


def write_history_lessons_docx(data: Dict[str, Any], path: Path) -> None:
    """Write a phone-readable .docx copy of the v9 guide."""
    doc = Document()
    for raw in history_lessons_markdown(data).splitlines():
        line = raw.rstrip()
        if not line:
            continue
        if line.startswith("#"):
            level = len(line) - len(line.lstrip("#"))
            text = line.lstrip("#").strip()
            doc.add_heading(text, level=min(level, 3) if level > 1 else 0)
            continue
        if line.startswith("|") and line.endswith("|"):
            cells = [c.strip() for c in line.strip("|").split("|")]
            if all(c and set(c) <= set("-: ") for c in cells):
                continue
            rows = getattr(doc, "_v12_table_rows", None)
            if rows is None:
                rows = []
                doc._v12_table_rows = rows
            rows.append(cells)
            continue
        rows = getattr(doc, "_v12_table_rows", None)
        if rows:
            _v12_flush_table(doc, rows)
            doc._v12_table_rows = None
        bullet = line.lstrip().startswith("- ")
        if bullet:
            line = line.lstrip()[2:]
        p = doc.add_paragraph(style="List Bullet" if bullet else None)
        # Render **bold** markers.
        parts = line.split("**")
        for idx, part in enumerate(parts):
            part = part.replace("*", "") if idx % 2 == 0 else part
            if not part:
                continue
            run = p.add_run(part)
            run.bold = idx % 2 == 1
        if line.startswith("*") and line.endswith("*") and "**" not in line:
            for run in p.runs:
                run.italic = True
    rows = getattr(doc, "_v12_table_rows", None)
    if rows:
        _v12_flush_table(doc, rows)
    doc.save(str(path))



# ---------------------------------------------------------------------------
# v15: forward-looking plan and the two purpose questions.
# Optional JSON fields:
#   history_lessons.forward_plan: horizon, pillars[{pillar, history_shows,
#     carry_forward, next_step}], status
#   purpose_questions: intro, co_stewards_live_for, co_stewards_die_for,
#     young_adult_live_for, young_adult_die_for, renewal
# Missing fields become open prompts. Answers are never filled in for a family.
# Existing family files keep working.
# ---------------------------------------------------------------------------
V15_OPEN = "(Open prompt: the family answers in its own words.)"
V15_DRAFT = "(Draft prompt: the family confirms or edits this.)"


def get_forward_plan(data: Dict[str, Any]) -> Dict[str, Any]:
    cfg = data.get("history_lessons") or {}
    if not isinstance(cfg, dict):
        cfg = {}
    fp = cfg.get("forward_plan") or data.get("forward_plan") or {}
    if not isinstance(fp, dict):
        fp = {}
    rows = []
    raw_rows = fp.get("pillars") if isinstance(fp.get("pillars"), list) else []
    by_name = {}
    for row in raw_rows:
        if isinstance(row, dict) and _v9_text(row.get("pillar")):
            by_name[_v9_text(row.get("pillar"))] = row
    pillars = data.get("pillars") or []
    names = [_v9_text(p.get("pillar")) for p in pillars if isinstance(p, dict) and _v9_text(p.get("pillar"))]
    for name in by_name:
        if name not in names:
            names.append(name)
    lessons = get_history_lessons(data)
    for name in names:
        row = by_name.get(name) or {}
        shows = _v9_text(row.get("history_shows"))
        if not shows:
            bits = []
            for e in lessons["entries"]:
                if e.get("pillar") == name and e.get("lesson") and e["lesson"] != V9_LESSON_PROMPT:
                    bits.append(f"{e['source']}: {e['lesson']}")
            shows = " ".join(bits) if bits else V15_OPEN
        carry = _v9_text(row.get("carry_forward"))
        if not carry:
            for p in pillars:
                if isinstance(p, dict) and _v9_text(p.get("pillar")) == name and _v9_text(p.get("standard")):
                    carry = _v9_text(p.get("standard")) + " " + V15_DRAFT
                    break
            carry = carry or V15_OPEN
        step = _v9_text(row.get("next_step")) or V15_OPEN
        rows.append({
            "pillar": name,
            "history_shows": shows,
            "carry_forward": carry,
            "next_step": step,
            "has_step": step != V15_OPEN,
        })
    return {
        "has_horizon": bool(_v9_text(fp.get("horizon"))),
        "horizon": _v9_text(fp.get("horizon")) or "(Open prompt: what do we hope our children and grandchildren will be known for?)",
        "rows": rows,
        "status": _v9_text(fp.get("status")),
    }


def forward_plan_lines(data: Dict[str, Any]) -> List[str]:
    fp = get_forward_plan(data)
    lines = [
        "## Forward-Looking Plan",
        "",
        "Ancestry is the source. For each pillar, this plan sets what the family's history shows beside what the family wants the next generation to carry, and one next step at a rite or gathering the family already keeps. Drafts and open prompts stay marked until the family confirms them.",
        "",
    ]
    if fp["status"]:
        lines.extend([f"*Status: {fp['status']}*", ""])
    lines.extend([
        "| Pillar | What our history shows | What we want the next generation to carry | Next step at an existing rite or gathering |",
        "|---|---|---|---|",
    ])
    for row in fp["rows"]:
        lines.append("| " + " | ".join([row["pillar"], row["history_shows"], row["carry_forward"], row["next_step"]]) + " |")
    lines.extend([
        "",
        "**Horizon for the next generation:** " + fp["horizon"],
        "",
    ])
    return lines


def get_purpose_questions(data: Dict[str, Any]) -> Dict[str, str]:
    cfg = data.get("purpose_questions") or {}
    if not isinstance(cfg, dict):
        cfg = {}
    def val(key: str) -> str:
        return _v9_text(cfg.get(key)) or V15_OPEN
    return {
        "intro": _v9_text(cfg.get("intro")) or (
            "Two foundational purpose questions, tied to the Order of Authority and the pillars: "
            "What do you live for? What would you die for? They belong with Die Well, because living well now and dying well belong together. "
            "Each person answers in their own words."
        ),
        "co_stewards_live_for": val("co_stewards_live_for"),
        "co_stewards_die_for": val("co_stewards_die_for"),
        "young_adult_live_for": val("young_adult_live_for"),
        "young_adult_die_for": val("young_adult_die_for"),
        "renewal": val("renewal"),
    }


V15_YOUNG_OPEN = "(Open prompt: the young person answers in their own words.)"


def _v15_young_prompt(text: str) -> str:
    """Rites playbook: an unanswered young-adult prompt says the young person answers in their own words."""
    if text in (V15_OPEN, "(Open prompt: the young adult answers in their own words.)"):
        return V15_YOUNG_OPEN
    return text


def purpose_question_lines(data: Dict[str, Any], audience: str) -> List[str]:
    pq = get_purpose_questions(data)
    lines = ["## What Do You Live For? What Would You Die For?", "", pq["intro"], ""]
    if audience in ("die_well", "all"):
        lines.extend([
            "**Co-stewards, when building the charter, in your own words:**",
            "",
            f"- What do you live for? {pq['co_stewards_live_for']}",
            f"- What would you die for? {pq['co_stewards_die_for']}",
            "",
            "**Young adults, at the existing Age 18 rite, in their own words.** At Age 16, a young person may answer only \"What do you live for?\" The question \"What would you die for?\" waits until Age 18. Do not put the die-for question to young children.",
            "",
            f"- What do you live for? {pq['young_adult_live_for']}",
            f"- What would you die for? {pq['young_adult_die_for']}",
            "",
            "**Revisit at the annual renewal, at a gathering the family already keeps. No new recurring slot.**",
            "",
            f"- {pq['renewal']}",
            "",
        ])
    elif audience == "rites":
        lines.extend([
            "At the existing Age 18 rite, a young adult answers both questions in their own words. At Age 16, a young person may answer only \"What do you live for?\" Do not put the die-for question to young children.",
            "",
            f"- **Age 16 — What do you live for?** {_v15_young_prompt(pq['young_adult_live_for'])}",
            f"- **Age 18 — What do you live for?** {_v15_young_prompt(pq['young_adult_live_for'])}",
            f"- **Age 18 — What would you die for?** {_v15_young_prompt(pq['young_adult_die_for'])}",
            "",
        ])
    elif audience == "renewal":
        lines.extend([
            "Revisit both questions at this existing annual review. Co-stewards answer in their own words. No new recurring slot.",
            "",
            f"- What do you live for? {pq['co_stewards_live_for']}",
            f"- What would you die for? {pq['co_stewards_die_for']}",
            f"- Renewal note: {pq['renewal']}",
            "",
        ])
    return lines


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
        # v3 backward-compatible durable legacy extensions
        "co_stewards": [],
        "charter_anchor": "",
        "non_negotiable_dates": [],
        "children": [],
        "collapse_ledger": [],
        "drift_audit": {},
        "chronicle_entries": [],
        "verification_guardrails": [],
        # v4 backward-compatible Alliance-House & Multi-Surname Legacy extensions
        "legacy_model": "blended",
        "marriage_and_formation_standards": {},
        "allied_households": [],
        # v5 optional verified marriage guidepost chapters & courtship interview prompts
        "marriage_guideposts": {},
        # v6 optional patrimony ledger, reading canon, prayer ledger, co-steward review, sealed letters
        "patrimony_ledger": {},
        "reading_canon": [],
        "prayer_ledger": {},
        "co_steward_review": {},
        "sealed_letters": {},
        # v7 optional order of authority, restraint & duty, and beyond-the-household fields
        "order_of_authority": {},
        "rite_restraint_and_duty": {},
        "marriage_restraint_and_duty": [],
        "beyond_the_household": {},
        # v8 optional Die Well field
        "die_well": {},
        # v9 optional "What Our History Gives the Next Generation" guide
        "history_lessons": {},
        # v15 optional purpose questions
        "purpose_questions": {},
        "family_practices": [],
    }

    if json_path and json_path.exists():
        with json_path.open("r", encoding="utf-8") as f:
            loaded = json.load(f)
        if not isinstance(loaded, dict):
            raise ValueError("The family JSON must contain an object.")
        data["family_practices"] = loaded.get("family_practices", [])
        for key in (
            "family_name", "motto", "mission", "reunion_next",
            "charter_anchor", "drift_audit", "marriage_and_formation_standards", "marriage_guideposts",
            "patrimony_ledger", "prayer_ledger", "co_steward_review", "sealed_letters",
            "order_of_authority", "rite_restraint_and_duty", "beyond_the_household",
            "die_well",
            "history_lessons", "forward_plan",
            "purpose_questions",
        ):
            if loaded.get(key):
                data[key] = loaded[key]
        if loaded.get("legacy_model") in VALID_LEGACY_MODELS:
            data["legacy_model"] = loaded["legacy_model"]
        for key in (
            "lineage", "cousins", "calendar_events", "pillars", "stories",
            "co_stewards", "non_negotiable_dates", "children",
            "collapse_ledger", "chronicle_entries", "verification_guardrails",
            "allied_households", "reading_canon", "marriage_restraint_and_duty",
        ):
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
                "pillar": "Faith",
                "standard": "Speak the truth, keep your word, and anchor the home in gratitude and the family's faith.",
                "weekly_practice": "Sunday family dinner with a shared blessing and gratitude round.",
                "annual_tradition": "New Year's Eve reading of the Family Charter.",
                "milestones": "Ages 6-12: memorize family motto; Ages 13-18: lead dinner table discussion; Adult: mentor a younger cousin.",
                "steward": "Parents & Elders",
            },
            {
                "pillar": "Family",
                "standard": "Cousins are a lifelong network, not strangers who share a surname. Keep family traditions on the calendar.",
                "weekly_practice": "Call, text, or write one extended relative each week.",
                "annual_tradition": "Quarterly family digest and biennial cousin reunion.",
                "milestones": "Ages 6-12: write postcards to cousins; Ages 13-18: help organize reunion games; Adult: host a branch gathering.",
                "steward": "Cousin Network Coordinator",
            },
            {
                "pillar": "Service",
                "standard": "Leave every community, neighbor, and table better than you found it. Service may be civic, community, or military; military service is not required.",
                "weekly_practice": "One unprompted act of service inside or outside the home.",
                "annual_tradition": "Thanksgiving week community service project together.",
                "milestones": "Ages 6-12: neighbor chore; Ages 13-18: lead a service project; Adult: civic leadership, or military service if chosen.",
                "steward": "Whole Family",
            },
            {
                "pillar": "Intellectual",
                "standard": "Read deeply, ask hard questions, and verify claims against primary sources.",
                "weekly_practice": "Read aloud or share one book/history insight at the table.",
                "annual_tradition": "Summer family reading list shared across cousins.",
                "milestones": "Ages 6-12: read one biography/year; Ages 13-18: interview an elder and write their story; Adult: steward the archive.",
                "steward": "Family Historian",
            },
            {
                "pillar": "Physical",
                "standard": "Build strong bodies, embrace hard outdoor work, and finish what you start.",
                "weekly_practice": "Family walk, hike, or outdoor workout every weekend.",
                "annual_tradition": "Annual family hike, 5K, or campout.",
                "milestones": "Ages 6-12: first 3-mile hike; Ages 13-18: complete a backcountry trip or endurance race; Adult: keep training.",
                "steward": "Family Activity Lead",
            },
        ]

    existing_cal_titles = {str(e.get("title", "")).lower() for e in data["calendar_events"]}
    for nnd in data.get("non_negotiable_dates", []):
        md_raw = str(nnd.get("month_day", "")).strip()
        m_match = re.match(r"^(\d{1,2})-(\d{1,2})$", md_raw)
        title = str(nnd.get("title", "")).strip()
        if m_match and title and title.lower() not in existing_cal_titles:
            mm_i, dd_i = int(m_match.group(1)), int(m_match.group(2))
            if 1 <= mm_i <= 12 and 1 <= dd_i <= 31:
                data["calendar_events"].append({
                    "month": mm_i,
                    "day": dd_i,
                    "type": "Family Tradition",
                    "title": title,
                    "person_or_pillar": nnd.get("pillar", "Family"),
                    "year_origin": "",
                    "prompt": nnd.get("notes", f"Non-negotiable annual family anchor ({nnd.get('pillar', 'Traditions')})."),
                })
                existing_cal_titles.add(title.lower())

    family_practices.validate(data, {age for age, _, _ in get_rite_milestones(data["legacy_model"])})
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
    ws_rites = wb.create_sheet("Rites & Pace Tracker")
    ws_patrimony = wb.create_sheet("Patrimony & Household Ledger")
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
        "Order of authority (above the pillars): " + get_order_of_authority(data)["statement"],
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

    # Keep the action plan beside the standards without changing the eight-tab layout.
    practice_header = pil_sum_row + 3
    ws_pillars.merge_cells(start_row=practice_header - 1, start_column=1, end_row=practice_header - 1, end_column=6)
    banner = ws_pillars.cell(practice_header - 1, 1, "WHAT WE WANT TO PASS ON   /   Record dated reviews in family_practices in your family JSON.")
    banner.font, banner.fill = hdr_font, subhdr_fill
    ws_pillars.row_dimensions[practice_header - 1].height = 22
    for col, label in enumerate(("Pillar", "Practice and occasion", "Guide and learner", "Let them lead",
                                 "In their own home", "Latest review and next step"), 1):
        cell = ws_pillars.cell(practice_header, col, label)
        cell.fill, cell.font, cell.border = hdr_fill, hdr_font, hdr_border
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    ws_pillars.row_dimensions[practice_header].height = 30
    for col, width in zip("ABCDEF", (20, 42, 30, 38, 42, 38)):
        ws_pillars.column_dimensions[col].width = width
    for r in range(pil_start, pil_end + 1):
        ws_pillars.row_dimensions[r].height = 88
    def text_rows(sheet, start, title, headers, rows):
        """A read-only snapshot outside the live formula and filter ranges."""
        sheet.merge_cells(start_row=start, start_column=1, end_row=start, end_column=len(headers))
        bar = sheet.cell(start, 1, title)
        bar.font, bar.fill = hdr_font, subhdr_fill
        sheet.row_dimensions[start].height = 22
        for col, heading in enumerate(headers, 1):
            cell = sheet.cell(start + 1, col, heading)
            cell.font, cell.fill, cell.border = hdr_font, hdr_fill, hdr_border
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        sheet.row_dimensions[start + 1].height = 36
        for row, values in enumerate(rows, start + 2):
            for col, value in enumerate(values, 1):
                cell = sheet.cell(row, col, value)
                cell.data_type = "s"
                cell.font, cell.fill, cell.border = body_font, zebra if row % 2 else white_fill, thin
                cell.alignment = Alignment(vertical="center", wrap_text=True)
            sheet.row_dimensions[row].height = 106

    items = data.get("family_practices", [])
    for idx, item in enumerate(items or [{}], 1):
        notes = family_practices.reviews(item, as_of)
        latest = notes[-1] if notes else {}
        review = (f"{latest['date']} · {latest['decision']}\n{latest.get('next_step', '')}" if latest
                  else item.get("review_at") or "Ask what worked at the next gathering.")
        values = (item.get("pillar") or "Choose a pillar",
                  "\n".join(filter(None, (family_practices.linked_name(item) if item else "", item.get("occasion"))))
                  or "What small job can we do together?",
                  (item.get("mentor") or "Who can show us?") + "\n→ " + (item.get("learner") or "Who wants a turn?"),
                  item.get("teach_back") or "What can they teach someone else?",
                  item.get("household") or "What would they keep or change?", review)
        row = practice_header + idx
        for col, text in enumerate(values, 1):
            cell = ws_pillars.cell(row, col, text)
            cell.data_type = "s"
            cell.fill, cell.border = (zebra if idx % 2 else white_fill), thin
            cell.font = bold_font if col == 1 else body_font
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        ws_pillars.row_dimensions[row].height = 100

    # ------------------------------------------------------------------
    # Tab 6: Rites & Pace Tracker (v3 Live-Formula Milestone Tracker)
    # ------------------------------------------------------------------
    rites_headers = [
        "Child Name", "Birth Year", "Current Age", "Milestone Age",
        "Rite / Pace Check", "Target Year", "Years Until", "Status",
        "Milestone Focus & Notes",
        "Restraint & Duty (v7)", "Completion note · what happened?",
    ]
    _style_banner(
        ws_rites, len(rites_headers),
        f"{family_name} — Rites of Passage & Age-Indexed Pace Tracker",
        "Past dates prompt a review. Enter a completion note in K only after the rite. Save it in family JSON before regenerating.",
    )

    children_list = data.get("children") or []
    rites_entries: List[Tuple[int, str, int, int, str, str, str, str]] = []
    for ch in children_list:
        cname = str(ch.get("name", "")).strip()
        byear = ch.get("birth_year")
        if not cname or byear is None:
            continue
        byear_i = int(byear)
        custom_note = str(ch.get("notes", "")).strip()
        for m_age, m_title, m_focus in get_rite_milestones(str(data.get("legacy_model", "blended"))):
            note_txt = m_focus if not custom_note else (f"{m_focus} ({custom_note})" if m_age == 7 else m_focus)
            completed = ch.get("completed_rites", {}).get(str(m_age), "")
            rites_entries.append((byear_i + m_age, cname, byear_i, m_age, m_title, note_txt, get_rite_restraint(data, m_age), completed))
    rites_entries.sort(key=lambda x: (x[0], x[1], x[3]))

    rites_hdr_row = 6
    rites_start = 7
    rites_end = rites_start + max(len(rites_entries), 1) - 1

    kpi_defs = [
        (1, "Completed:", f"=COUNTIF(H{rites_start}:H{rites_end},\"COMPLETED\")"),
        (3, "Active (<=1 yr):", f"=COUNTIF(H{rites_start}:H{rites_end},\"ACTIVE\")"),
        (5, "Upcoming:", f"=COUNTIF(H{rites_start}:H{rites_end},\"UPCOMING\")"),
        (
            7,
            "Next Milestone Year:",
            f"=IF(COUNTIF(H{rites_start}:H{rites_end},\"ACTIVE\")>0,"
            f"INDEX(F{rites_start}:F{rites_end},MATCH(\"ACTIVE\",H{rites_start}:H{rites_end},0)),"
            f"IF(COUNTIF(H{rites_start}:H{rites_end},\"UPCOMING\")>0,"
            f"INDEX(F{rites_start}:F{rites_end},MATCH(\"UPCOMING\",H{rites_start}:H{rites_end},0)),\"None\"))",
        ),
    ]
    for col_k, lbl_k, fml_k in kpi_defs:
        ck_l = ws_rites.cell(row=4, column=col_k, value=lbl_k)
        ck_v = ws_rites.cell(row=4, column=col_k + 1, value=fml_k)
        ck_l.font = bold_font
        ck_l.fill = zebra
        ck_l.border = thin
        ck_l.alignment = Alignment(horizontal="right", vertical="center")
        ck_v.font = bold_font
        ck_v.fill = white_fill
        ck_v.border = thin
        ck_v.alignment = Alignment(horizontal="center", vertical="center")
        ck_v.number_format = "0"
    ws_rites.row_dimensions[4].height = 22
    ws_rites.row_dimensions[5].height = 8

    for col_idx, h in enumerate(rites_headers, start=1):
        c = ws_rites.cell(row=rites_hdr_row, column=col_idx, value=h)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = hdr_border
    ws_rites.row_dimensions[rites_hdr_row].height = 24

    def milestone_status(r: int) -> str:
        return (f'=IF(ISNUMBER(G{r}),IF(LEN(TRIM(K{r}))>0,"COMPLETED",'
                f'IF(G{r}<0,"REVIEW",IF(G{r}<=1,"ACTIVE","UPCOMING"))),"")')

    if rites_entries:
        for idx, (_ty, cname, byear_i, m_age, m_title, m_focus, m_restraint, completed) in enumerate(rites_entries):
            r = rites_start + idx
            fill = zebra if idx % 2 == 1 else white_fill
            vals = [
                cname,
                byear_i,
                f"=YEAR('Family Dashboard'!$B$4)-B{r}",
                m_age,
                m_title,
                f"=B{r}+D{r}",
                f"=F{r}-YEAR('Family Dashboard'!$B$4)",
                milestone_status(r),
                m_focus,
                m_restraint,
                completed,
            ]
            for col_idx, v in enumerate(vals, start=1):
                cell = ws_rites.cell(row=r, column=col_idx, value=v)
                cell.font = bold_font if col_idx in (1, 5) else body_font
                cell.fill = fill
                cell.border = thin
                if col_idx in (2, 3, 4, 6, 7):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    cell.number_format = "0"
                elif col_idx == 8:
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    if col_idx == 11:
                        cell.data_type = "s"
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            ws_rites.row_dimensions[r].height = 90
    else:
        r = rites_start
        vals = [
            "(Add children in family JSON)",
            "",
            f"=IF(ISNUMBER(B{r}),YEAR('Family Dashboard'!$B$4)-B{r},\"\")",
            "",
            "Milestone rows auto-populate for Ages 7, 12, 16, 18, 21, 25, 30",
            f"=IF(AND(ISNUMBER(B{r}),ISNUMBER(D{r})),B{r}+D{r},\"\")",
            f"=IF(ISNUMBER(F{r}),F{r}-YEAR('Family Dashboard'!$B$4),\"\")",
            milestone_status(r),
            "Add children: [{name, birth_year}] to your family JSON to activate live milestone tracking.",
            "Each rite also carries a restraint-and-duty element (see rites_of_passage_playbook.md).",
        ]
        for col_idx, v in enumerate(vals, start=1):
            cell = ws_rites.cell(row=r, column=col_idx, value=v)
            cell.font = Font(name="Calibri", size=9, italic=True, color=TEXT_MUTED_HEX)
            cell.fill = white_fill
            cell.border = thin
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_rites.row_dimensions[r].height = 26

    ws_rites.freeze_panes = "A7"
    ws_rites.auto_filter.ref = f"A6:K{rites_end}"
    for status in ("COMPLETED", "REVIEW", "ACTIVE", "UPCOMING"):
        bg, fg = STATUS_STYLES[status]
        ws_rites.conditional_formatting.add(f"H{rites_start}:H{rites_end}", FormulaRule(
            formula=[f'$H{rites_start}="{status}"'], fill=PatternFill("solid", fgColor=bg),
            font=Font(bold=True, color=fg)))
    _auto_fit(ws_rites, min_width=12, max_width=46)
    ws_rites.column_dimensions["A"].width = 22
    ws_rites.column_dimensions["E"].width = 30
    ws_rites.column_dimensions["I"].width = 48
    ws_rites.column_dimensions["J"].width = 44
    ws_rites.column_dimensions["K"].width = 38
    linked_rites = [item for item in items if item.get("rite_age")]
    if linked_rites:
        text_rows(ws_rites, rites_end + 3, "PRACTICES TO TRY   /   Record completion separately in column K",
                  ("Age", "Practice ID", "Pillar", "Guide", "Practice", "Learner", "Holding", "Review at",
                   "Decision to offer", "Boundaries", "Teach someone else"),
                  [[item.get(key, "") for key in ("rite_age", "practice_id", "pillar", "mentor", "practice",
                    "learner", "holding_id", "review_at", "entrusted_decision", "limits", "teach_back")]
                   for item in linked_rites])

    # ------------------------------------------------------------------
    # Tab 7: Methodology & Privacy Guide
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
    # Tab 8: Patrimony & Household Ledger (v6 — Blank Values by Default)
    # ------------------------------------------------------------------
    pat_cfg = data.get("patrimony_ledger") or {}
    pat_disclaimer = pat_cfg.get(
        "disclaimer",
        "Planning & stewardship framework only — NOT legal, tax, or estate-planning advice. Leave real figures blank until filled privately with your co-steward and professional advisors.",
    )
    pat_headers = [
        "ID", "Asset / Holding", "Asset Class",
        "Estimated Value (Blank Until Filled)", "Annual Stewardship Role",
        "Target Branch / Ownership", "Notes",
        "Stated Purpose (v7)", "Prepared Steward (v7)",
    ]
    _style_banner(
        ws_patrimony, len(pat_headers),
        f"{family_name} — Patrimony & Multi-Generational Household Ledger",
        pat_disclaimer,
    )

    ws_patrimony.merge_cells("A4:I4")
    sec_a = ws_patrimony.cell(row=4, column=1, value="SECTION A: PATRIMONY VS. LIQUID-CASH AUDIT (Productive/Durable Assets vs. Consumable Liquidity)")
    sec_a.font = hdr_font
    sec_a.fill = subhdr_fill
    sec_a.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_patrimony.row_dimensions[4].height = 22

    for col_idx, h in enumerate(pat_headers, start=1):
        c = ws_patrimony.cell(row=5, column=col_idx, value=h)
        c.font = hdr_font
        c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = hdr_border
    ws_patrimony.row_dimensions[5].height = 24

    holdings = pat_cfg.get("holdings") or [
        {"id": "PAT-01", "name": "Mother-House Home & Hospitality Anchor", "asset_class": "Patrimony — Land / Home", "value": None, "role": "Hosts annual Clan Gathering and off-cycle holiday anchor", "target_owner": "Mother-House (Shared Anchor)", "notes": "Absorbs hosting friction; never a source of sibling turf wars."},
        {"id": "PAT-02", "name": "Family Operating Enterprise(s)", "asset_class": "Patrimony — Family Enterprise", "value": None, "role": "Productive enterprise teaching work ethic & stewardship", "target_owner": "Stewarded by earned competence", "notes": "Keep governance arm's-length; avoid passive entitlement."},
        {"id": "PAT-03", "name": "Productive Real Assets / Land", "asset_class": "Patrimony — Productive / Real", "value": None, "role": "Long-horizon non-liquid patrimony", "target_owner": "Long-term family stewardship", "notes": "Fill in privately; consult estate attorney/CPA."},
        {"id": "PAT-04", "name": "Pull-Based Formation & Crisis Reserve", "asset_class": "Strategic Reserve", "value": None, "role": "Deployed on pull for births, crises, or clean-gift formation launches", "target_owner": "Mother-House Reserve", "notes": "Decide purpose up front; give cleanly with zero strings after."},
        {"id": "PAT-05", "name": "Liquid Cash & Marketable Securities", "asset_class": "Liquid — Cash / Marketable", "value": None, "role": "Operating liquidity and charitable margin", "target_owner": "Co-Stewards", "notes": "Avoid pure liquid-cash drift across generations."},
    ]
    pat_start = 6
    for idx_h, h_item in enumerate(holdings):
        r = pat_start + idx_h
        raw_val = h_item.get("value")
        val_num = float(raw_val) if isinstance(raw_val, (int, float)) else None
        row_vals = [
            h_item.get("id", f"PAT-{idx_h+1:02d}"),
            h_item.get("name", ""),
            h_item.get("asset_class", "Patrimony — Productive / Real"),
            val_num,
            h_item.get("role", ""),
            h_item.get("target_owner", ""),
            h_item.get("notes", ""),
            str(h_item.get("purpose") or h_item.get("stated_purpose") or "").strip() or V7_PURPOSE_PROMPT,
            str(h_item.get("prepared_steward") or "").strip() or V7_STEWARD_PROMPT,
        ]
        fill = zebra if idx_h % 2 == 1 else white_fill
        for col_idx, val in enumerate(row_vals, start=1):
            c = ws_patrimony.cell(row=r, column=col_idx, value=val)
            c.font = body_font
            c.fill = fill
            c.border = thin
            if col_idx == 1:
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx == 4:
                c.alignment = Alignment(horizontal="right", vertical="center")
                c.number_format = "$#,##0"
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_patrimony.row_dimensions[r].height = 24
    pat_end = max(pat_start, pat_start + len(holdings) - 1)

    pat_sum_row = pat_end + 1
    ws_patrimony.cell(row=pat_sum_row, column=1, value="TOTAL").font = bold_font
    ws_patrimony.cell(row=pat_sum_row, column=2, value=f"=COUNTA(B{pat_start}:B{pat_end})").font = bold_font
    ws_patrimony.cell(row=pat_sum_row, column=3, value="Tracked Holdings").font = Font(name="Calibri", size=9, italic=True, color=TEXT_MUTED_HEX)
    c_tot = ws_patrimony.cell(row=pat_sum_row, column=4, value=f"=SUM(D{pat_start}:D{pat_end})")
    c_tot.font = bold_font
    c_tot.number_format = "$#,##0"
    ws_patrimony.cell(row=pat_sum_row, column=5, value="Patrimony Share (%):").font = bold_font
    c_pct = ws_patrimony.cell(
        row=pat_sum_row,
        column=6,
        value=f'=IF(SUM(D{pat_start}:D{pat_end})=0,0,SUMIF(C{pat_start}:C{pat_end},"Patrimony*",D{pat_start}:D{pat_end})/SUM(D{pat_start}:D{pat_end}))',
    )
    c_pct.font = bold_font
    c_pct.number_format = "0.0%"
    ws_patrimony.cell(row=pat_sum_row, column=7, value=f'=SUMIF(C{pat_start}:C{pat_end},"Patrimony*",D{pat_start}:D{pat_end})').number_format = "$#,##0"
    for col_idx in range(1, 10):
        ws_patrimony.cell(row=pat_sum_row, column=col_idx).border = thin
    ws_patrimony.cell(row=pat_sum_row, column=8, value="Purpose & steward: fill privately").font = Font(name="Calibri", size=9, italic=True, color=TEXT_MUTED_HEX)
    ws_patrimony.row_dimensions[pat_sum_row].height = 22

    # Section B: Allied Family Formation Support & Zero-Strings Reconciliation Ledger
    sec_b_row = pat_sum_row + 2
    ws_patrimony.merge_cells(start_row=sec_b_row, start_column=1, end_row=sec_b_row, end_column=9)
    sec_b = ws_patrimony.cell(
        row=sec_b_row,
        column=1,
        value="SECTION B: ALLIED FAMILY FORMATION SUPPORT — ZERO-STRINGS RECONCILIATION LEDGER",
    )
    sec_b.font = hdr_font
    sec_b.fill = hdr_fill
    sec_b.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_patrimony.row_dimensions[sec_b_row].height = 22

    sup_headers = [
        "ID", "Allied Household / Purpose", "Support Mode",
        "Commitment (Blank Until Filled)", "Up-Front Purpose Decided",
        "Zero-Strings / Sovereignty Check", "Status",
        "Stated Purpose (v7)", "Prepared Steward (v7)",
    ]
    sup_hdr_row = sec_b_row + 1
    for col_idx, h in enumerate(sup_headers, start=1):
        c = ws_patrimony.cell(row=sup_hdr_row, column=col_idx, value=h)
        c.font = hdr_font
        c.fill = subhdr_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = hdr_border
    ws_patrimony.row_dimensions[sup_hdr_row].height = 24

    sup_entries = pat_cfg.get("formation_support_entries") or [
        {"id": "SUP-01", "purpose": "Allied Household Launch / First-Home Seed", "mode": "Clean Gift (Zero Strings)", "amount": None, "upfront_purpose": "Decided privately up front by co-stewards before offering.", "sovereignty_check": "Zero veto over home, budget, or church after transfer.", "status": "Planned"},
        {"id": "SUP-02", "purpose": "Family Enterprise / Real-Estate Co-Investment", "mode": "Arm's-Length Deal (Written Terms)", "amount": None, "upfront_purpose": "Written agreement with clear equity/repayment and exit terms.", "sovereignty_check": "Business accountability separated cleanly from family affection.", "status": "Template"},
        {"id": "SUP-03", "purpose": "Annual Clan Gathering & Shared Hospitality", "mode": "Shared Mother-House Patrimony", "amount": None, "upfront_purpose": "Mother-House absorbs hosting cost so showing up is pure relief.", "sovereignty_check": "Magnetic, never mandatory; zero holiday turf wars.", "status": "Active"},
    ]
    sup_start = sup_hdr_row + 1
    for idx_s, s_item in enumerate(sup_entries):
        r = sup_start + idx_s
        raw_amt = s_item.get("amount")
        amt_num = float(raw_amt) if isinstance(raw_amt, (int, float)) else None
        s_vals = [
            s_item.get("id", f"SUP-{idx_s+1:02d}"),
            s_item.get("purpose", ""),
            s_item.get("mode", "Clean Gift (Zero Strings)"),
            amt_num,
            s_item.get("upfront_purpose", ""),
            s_item.get("sovereignty_check", ""),
            s_item.get("status", "Planned"),
            str(s_item.get("stated_purpose") or s_item.get("upfront_purpose") or "").strip() or V7_PURPOSE_PROMPT,
            str(s_item.get("prepared_steward") or "").strip() or V7_STEWARD_PROMPT,
        ]
        fill = zebra if idx_s % 2 == 1 else white_fill
        for col_idx, val in enumerate(s_vals, start=1):
            c = ws_patrimony.cell(row=r, column=col_idx, value=val)
            c.font = body_font
            c.fill = fill
            c.border = thin
            if col_idx in (1, 7):
                c.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx == 4:
                c.alignment = Alignment(horizontal="right", vertical="center")
                c.number_format = "$#,##0"
            else:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_patrimony.row_dimensions[r].height = 26
    sup_end = max(sup_start, sup_start + len(sup_entries) - 1)

    sup_sum_row = sup_end + 1
    ws_patrimony.cell(row=sup_sum_row, column=1, value="SUMMARY").font = bold_font
    ws_patrimony.cell(row=sup_sum_row, column=2, value=f"=COUNTA(B{sup_start}:B{sup_end})").font = bold_font
    ws_patrimony.cell(row=sup_sum_row, column=3, value=f'=COUNTIF(C{sup_start}:C{sup_end},"Clean Gift*")').font = bold_font
    c_sup_tot = ws_patrimony.cell(row=sup_sum_row, column=4, value=f"=SUM(D{sup_start}:D{sup_end})")
    c_sup_tot.font = bold_font
    c_sup_tot.number_format = "$#,##0"
    ws_patrimony.cell(row=sup_sum_row, column=5, value=f'=COUNTIF(C{sup_start}:C{sup_end},"Arm*Length*")').font = bold_font
    ws_patrimony.cell(row=sup_sum_row, column=6, value=f'=COUNTIF(C{sup_start}:C{sup_end},"Shared*")').font = bold_font
    ws_patrimony.cell(row=sup_sum_row, column=7, value="Clean / Arm's-Length / Shared").font = Font(name="Calibri", size=9, italic=True, color=TEXT_MUTED_HEX)
    for col_idx in range(1, 10):
        ws_patrimony.cell(row=sup_sum_row, column=col_idx).border = thin
    ws_patrimony.row_dimensions[sup_sum_row].height = 22
    # Section C (v8): Die Well — optional private prompts, location pointers only
    dw = get_die_well(data)
    sec_c_row = sup_sum_row + 2
    ws_patrimony.merge_cells(start_row=sec_c_row, start_column=1, end_row=sec_c_row, end_column=9)
    sec_c = ws_patrimony.cell(
        row=sec_c_row,
        column=1,
        value="SECTION C: DIE WELL (v8, OPTIONAL) — PREPARATION, HANDOFF & MEMORIAL WISHES (Private; location pointers only)",
    )
    sec_c.font = hdr_font
    sec_c.fill = hdr_fill
    sec_c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_patrimony.row_dimensions[sec_c_row].height = 22

    dw_intro_row = sec_c_row + 1
    ws_patrimony.merge_cells(start_row=dw_intro_row, start_column=1, end_row=dw_intro_row, end_column=9)
    c_intro = ws_patrimony.cell(row=dw_intro_row, column=1, value=dw["intro"])
    c_intro.font = Font(name="Calibri", size=9, italic=True, color=TEXT_DARK_HEX)
    c_intro.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws_patrimony.row_dimensions[dw_intro_row].height = 32

    dw_hdr_row = dw_intro_row + 1
    for col_idx, h in ((1, "ID"), (2, "Die Well Item")):
        c = ws_patrimony.cell(row=dw_hdr_row, column=col_idx, value=h)
        c.font = hdr_font
        c.fill = subhdr_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = hdr_border
    ws_patrimony.merge_cells(start_row=dw_hdr_row, start_column=3, end_row=dw_hdr_row, end_column=9)
    c = ws_patrimony.cell(row=dw_hdr_row, column=3, value="Family Record or Open Prompt (Fill Privately)")
    c.font = hdr_font
    c.fill = subhdr_fill
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for col_idx in range(3, 10):
        ws_patrimony.cell(row=dw_hdr_row, column=col_idx).border = hdr_border
        ws_patrimony.cell(row=dw_hdr_row, column=col_idx).fill = subhdr_fill
    ws_patrimony.row_dimensions[dw_hdr_row].height = 20

    dw_rows = [(label, dw[key]) for key, label, _p in V8_DIE_WELL_FIELDS] + [("Annual Review", dw["review_rhythm"])]
    for idx_d, (label, val) in enumerate(dw_rows):
        r = dw_hdr_row + 1 + idx_d
        fill = zebra if idx_d % 2 == 1 else white_fill
        c1 = ws_patrimony.cell(row=r, column=1, value=f"DW-{idx_d+1:02d}")
        c2 = ws_patrimony.cell(row=r, column=2, value=label)
        ws_patrimony.merge_cells(start_row=r, start_column=3, end_row=r, end_column=9)
        c3 = ws_patrimony.cell(row=r, column=3, value=val)
        c1.font = body_font
        c2.font = bold_font
        c3.font = body_font if not str(val).startswith("(") else Font(name="Calibri", size=10, italic=True, color=TEXT_MUTED_HEX)
        for col_idx in range(1, 10):
            cc = ws_patrimony.cell(row=r, column=col_idx)
            cc.fill = fill
            cc.border = thin
        c1.alignment = Alignment(horizontal="center", vertical="center")
        c2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        c3.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_patrimony.row_dimensions[r].height = 30

    dw_note_row = dw_hdr_row + 1 + len(dw_rows)
    ws_patrimony.merge_cells(start_row=dw_note_row, start_column=1, end_row=dw_note_row, end_column=9)
    c_note = ws_patrimony.cell(row=dw_note_row, column=1, value=dw["note"])
    c_note.font = Font(name="Calibri", size=9, italic=True, color=TEXT_MUTED_HEX)
    c_note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws_patrimony.row_dimensions[dw_note_row].height = 28

    ws_patrimony.freeze_panes = "A6"
    _auto_fit(ws_patrimony)
    plans = [item for item in items if any(item.get(key) for key in family_practices.LEGACY_FIELDS)]
    if plans:
        for col in "ABCDEFGHI":
            ws_patrimony.column_dimensions[col].width = max(
                ws_patrimony.column_dimensions[col].width, 18 if col == "A" else 30)
        text_rows(ws_patrimony, dw_note_row + 2, "SECTION D · RESPONSIBILITIES AND SUCCESSION   /   Plans at export",
                  ("Practice", "Duty", "Who benefits", "Resource and holding ID", "Who tends it",
                   "Learner and rite age", "Decision to offer", "When to seek help", "What to look for"),
                  [(family_practices.linked_name(i), i.get("duty", ""), i.get("serves", ""),
                    "\n".join(filter(None, (i.get("resource"), i.get("holding_id")))), i.get("stewards", ""),
                    "\n".join(filter(None, (i.get("learner"), i.get("rite_age")))), i.get("entrusted_decision", ""),
                    i.get("limits", ""), i.get("sign_of_help", "")) for i in plans])
    decisions = family_practices.independent_decisions(data, as_of)
    if decisions:
        text_rows(ws_patrimony, dw_note_row + (len(plans) + 5 if plans else 2),
                  "DECISIONS REPORTED BY THE FAMILY   /   Dated observations",
                  ("Date", "Practice", "Observed", "Independent decision", "Effect on others",
                   "Still with mentor", "Choice", "Continuing duty", "Next step"),
                  [(n["date"], family_practices.linked_name(i), n["observed"], n["independent_decision"],
                    n.get("benefit", ""), n.get("still_with_mentor", ""), n["decision"],
                    n.get("duty_next", ""), n.get("next_step", "")) for i, n in decisions])

    # ------------------------------------------------------------------
    # Tab 1: Family Dashboard (Live Cross-Sheet Formulas)
    # v7 order: legacy first (order of authority, standards, rites, patrimony,
    # calendar & kin), then LINEAGE & EVIDENCE HEALTH as the supporting check.
    # All cross-sheet formulas reference sheet NAMES, so tab order is free.
    # ------------------------------------------------------------------
    _style_banner(
        ws_dash, 4,
        f"{family_name} — Family Legacy & Heritage Dashboard",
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

    dash_row = 6

    def _dash_section(title: str, fill_hex_font=None) -> None:
        nonlocal dash_row
        ws_dash.merge_cells(start_row=dash_row, start_column=1, end_row=dash_row, end_column=4)
        sc = ws_dash.cell(row=dash_row, column=1, value=title)
        sc.font = hdr_font
        sc.fill = subhdr_fill if fill_hex_font == "sub" else hdr_fill
        sc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_dash.row_dimensions[dash_row].height = 22
        dash_row += 1

    def _dash_rows(kpis: List[Tuple[str, Any, str, str]], bold_offsets: Tuple[int, ...] = ()) -> Dict[str, int]:
        nonlocal dash_row
        placed: Dict[str, int] = {}
        for offset, (label, formula, num_fmt, note) in enumerate(kpis):
            r = dash_row
            placed[label] = r
            fill = zebra if offset % 2 == 1 else white_fill
            c_l = ws_dash.cell(row=r, column=1, value=label)
            c_v = ws_dash.cell(row=r, column=2, value=formula)
            c_n = ws_dash.cell(row=r, column=3, value=note)
            ws_dash.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
            c_l.font = bold_font if offset in bold_offsets else body_font
            c_v.font = bold_font
            if num_fmt != "@":
                c_v.number_format = num_fmt
            c_v.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c_n.font = Font(name="Calibri", size=9, italic=True, color=TEXT_MUTED_HEX)
            c_n.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            for col_i in range(1, 5):
                cell = ws_dash.cell(row=r, column=col_i)
                cell.fill = fill
                cell.border = thin
            ws_dash.row_dimensions[r].height = 22
            dash_row += 1
        dash_row += 1  # blank spacer row
        return placed

    # Section: Order of Authority (v7)
    ooa = get_order_of_authority(data)
    _dash_section("ORDER OF AUTHORITY (ABOVE THE PILLARS)")
    _dash_rows([
        ("Highest Authority", ooa["highest_authority"], "@", "The authority the family answers to; it judges every other priority"),
        ("Order When Priorities Conflict", " > ".join(f"{i}. {x}" for i, x in enumerate(ooa["order"], start=1)), "@", "Used whenever comfort, status, or capability pulls against the highest standard"),
    ], bold_offsets=(0,))
    ws_dash.row_dimensions[dash_row - 3].height = 34
    ws_dash.row_dimensions[dash_row - 2].height = 34

    # Section: Culture, Standards & Annual Rhythm
    _dash_section("CULTURE, STANDARDS & ANNUAL RHYTHM")
    cult_rows = _dash_rows([
        ("Annual Calendar Events", f"=COUNTA('Annual Family Calendar'!D{cal_start}:D{cal_end})", "0", "Birthdays, ancestor anniversaries, traditions & reunions"),
        ("Ancestor Anniversaries ('On This Day')", f"=COUNTIF('Annual Family Calendar'!C{cal_start}:C{cal_end},\"Ancestor Anniversary\")", "0", "Calendar moments to tell ancestor stories as lessons for the next generation"),
        ("Core Family Pillars Defined", f"=COUNTA('Family Standards & Traditions'!A{pil_start}:A{pil_end})", "0", "Shared standards passed down across generations"),
        ("Plan set up", None, "@", "A calendar entry and at least one pillar"),
    ])
    r_cal = cult_rows["Annual Calendar Events"]
    r_pil = cult_rows["Core Family Pillars Defined"]

    _dash_section("WHAT WE WANT TO PASS ON", "sub")
    counts = family_practices.summary(data, as_of)
    _dash_rows([
        ("Practices Awaiting a First Review", counts["unreviewed"], "0", "See Family Standards & Traditions below the pillars"),
        ("Practices Reviewed", len(items) - counts["unreviewed"], "0", "One per practice with a dated note as of export"),
    ])

    _dash_section("SUCCESSION   /   What the family reported through " + as_of.isoformat())
    for label, value in family_practices.dashboard(data, as_of):
        ws_dash.merge_cells(start_row=dash_row, start_column=2, end_row=dash_row, end_column=4)
        for col, content in enumerate((label, value), 1):
            cell = ws_dash.cell(dash_row, col, content)
            cell.data_type = "s"
            cell.font, cell.border = bold_font if col == 1 else body_font, thin
            cell.fill = zebra if dash_row % 2 else white_fill
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        ws_dash.row_dimensions[dash_row].height = 52
        dash_row += 1
    dash_row += 1

    # Section: Rites of Passage
    _dash_section("RITES OF PASSAGE & PACE TRACKER")
    _dash_rows([
        ("Completed Milestones", f"=COUNTIF('Rites & Pace Tracker'!H{rites_start}:H{rites_end},\"COMPLETED\")", "0", "Rites and Pace Checks already completed"),
        ("Milestones to Review", f"=COUNTIF('Rites & Pace Tracker'!H{rites_start}:H{rites_end},\"REVIEW\")", "0", "Target year passed without a completion note"),
        ("Active Milestones (<= 1 Year)", f"=COUNTIF('Rites & Pace Tracker'!H{rites_start}:H{rites_end},\"ACTIVE\")", "0", "Milestones occurring this year or next"),
        ("Upcoming Milestones", f"=COUNTIF('Rites & Pace Tracker'!H{rites_start}:H{rites_end},\"UPCOMING\")", "0", "Future age-tiered rites scheduled ahead"),
        ("Next Milestone Target Year", "='Rites & Pace Tracker'!H4", "0", "Earliest upcoming or active milestone year across tracked children"),
        ("Rites With a Restraint & Duty Element", f"=COUNTA('Rites & Pace Tracker'!J{rites_start}:J{rites_end})", "0", "Each rite pairs its achievement with a restraint-and-duty test"),
    ])

    # Section: Patrimony
    _dash_section("PATRIMONY & HOUSEHOLD LEDGER (PLANNING ONLY)", "sub")
    _dash_rows([
        ("Patrimony & Reserve Holdings Tracked", f"='Patrimony & Household Ledger'!B{pat_sum_row}", "0", "Rows in Section A (values left blank until filled privately)"),
        ("Patrimony Share of Valued Holdings", f"='Patrimony & Household Ledger'!F{pat_sum_row}", "0.0%", "Non-liquid productive/real patrimony share (0% if unvalued)"),
        ("Formation Support Protocols Defined", f"='Patrimony & Household Ledger'!B{sup_sum_row}", "0", "Clean Gift, Arm's-Length Deal, or Shared Patrimony rows"),
        ("Holdings With a Stated Purpose", f"=SUMPRODUCT(('Patrimony & Household Ledger'!H{pat_start}:H{pat_end}<>\"\")*('Patrimony & Household Ledger'!H{pat_start}:H{pat_end}<>\"{V7_PURPOSE_PROMPT}\"))", "0", "Each holding tied to a stated purpose"),
        ("Holdings With a Prepared Steward", f"=SUMPRODUCT(('Patrimony & Household Ledger'!I{pat_start}:I{pat_end}<>\"\")*('Patrimony & Household Ledger'!I{pat_start}:I{pat_end}<>\"{V7_STEWARD_PROMPT}\"))", "0", "Each holding tied to a steward prepared to carry it"),
    ])

    # Section: Extended family & kin
    _dash_section("EXTENDED FAMILY & COUSIN NETWORK", "sub")
    kin_rows = _dash_rows([
        ("Living Kin & Cousins Tracked", f"=COUNTA('Cousin & Kin Network'!B{kin_start}:B{kin_end})", "0", "Extended family members in outreach directory"),
        ("Current Contacts (On Cadence)", f"=COUNTIF('Cousin & Kin Network'!J{kin_start}:J{kin_end},\"CURRENT\")", "0", "Contacted within target cadence"),
        ("Due Soon (>= 80% of Cadence)", f"=COUNTIF('Cousin & Kin Network'!J{kin_start}:J{kin_end},\"DUE SOON\")", "0", "Reach out in the next 1-2 weeks"),
        ("Overdue Contacts (Action Needed)", f"=COUNTIF('Cousin & Kin Network'!J{kin_start}:J{kin_end},\"OVERDUE\")", "0", "Past target cadence — schedule a call or note"),
        ("Kin Network Health Score", None, "0.0%", "Percentage of living kin currently on cadence"),
        ("Average Days Since Last Contact", f"=IF(COUNT('Cousin & Kin Network'!I{kin_start}:I{kin_end})=0,0,AVERAGE('Cousin & Kin Network'!I{kin_start}:I{kin_end}))", "0.0", "Mean days elapsed across tracked kin"),
    ], bold_offsets=(0, 4))
    r_kin_total = kin_rows["Living Kin & Cousins Tracked"]
    r_kin_current = kin_rows["Current Contacts (On Cadence)"]
    ws_dash.cell(row=kin_rows["Kin Network Health Score"], column=2, value=f"=IF(B{r_kin_total}=0,1,B{r_kin_current}/B{r_kin_total})")
    ws_dash.cell(
        row=cult_rows["Plan set up"], column=2,
        value=f'=IF(AND(B{r_cal}>0,B{r_pil}>0),"YES","IN PROGRESS")',
    )

    # Section: Lineage (supporting check) — placed below the legacy sections
    _dash_section("LINEAGE & EVIDENCE HEALTH (SUPPORTING CHECK FOR THE LEGACY)")
    lin_rows = _dash_rows([
        ("Total Lineage Entries", f"=COUNTA('Lineage Evidence Ledger'!B{lin_start}:B{lin_end})", "0", "Ancestors & family members in evidence ledger"),
        ("Proven Links (Direct Primary Source)", f"=COUNTIF('Lineage Evidence Ledger'!E{lin_start}:E{lin_end},\"Proven\")", "0", "Backed by Tier 1-2 original or derivative records"),
        ("Probable Links (Indirect Agreement)", f"=COUNTIF('Lineage Evidence Ledger'!E{lin_start}:E{lin_end},\"Probable\")", "0", "Supported by 2+ independent indirect sources"),
        ("Unverified Links (Research Queue)", f"=COUNTIF('Lineage Evidence Ledger'!E{lin_start}:E{lin_end},\"Unverified\")", "0", "Leads only — do not teach as proven fact"),
        ("Disproved Claims Flagged", f"=COUNTIF('Lineage Evidence Ledger'!E{lin_start}:E{lin_end},\"Disproved\")", "0", "Contradicted by higher-grade primary source"),
        ("Lineage Verification Rate (Proven + Probable)", None, "0.0%", "Share of ledger backed by primary or corroborating records"),
        ("Generations Covered", f"=IF(COUNT('Lineage Evidence Ledger'!C{lin_start}:C{lin_end})=0,0,MAX('Lineage Evidence Ledger'!C{lin_start}:C{lin_end}))", "0", "Highest generation number tracked in ledger"),
    ], bold_offsets=(0, 5))
    r_lin_total = lin_rows["Total Lineage Entries"]
    r_lin_proven = lin_rows["Proven Links (Direct Primary Source)"]
    r_lin_prob = lin_rows["Probable Links (Indirect Agreement)"]
    ws_dash.cell(
        row=lin_rows["Lineage Verification Rate (Proven + Probable)"], column=2,
        value=f"=IF(B{r_lin_total}=0,0,(B{r_lin_proven}+B{r_lin_prob})/B{r_lin_total})",
    )

    ws_dash.column_dimensions["A"].width = 44
    ws_dash.column_dimensions["B"].width = 22
    ws_dash.column_dimensions["C"].width = 34
    ws_dash.column_dimensions["D"].width = 24
    ws_dash.freeze_panes = "A6"

    # v7: legacy tabs first, lineage as the supporting check near the end.
    _tab_order = [
        "Family Dashboard",
        "Family Standards & Traditions",
        "Rites & Pace Tracker",
        "Patrimony & Household Ledger",
        "Annual Family Calendar",
        "Cousin & Kin Network",
        "Lineage Evidence Ledger",
        "Methodology & Privacy Guide",
    ]
    wb._sheets = [wb[name] for name in _tab_order]
    wb.active = 0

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
    rk = p_kicker.add_run("LIVING LEGACY FAMILY CHARTER & STANDARDS")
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

    co_stewards = data.get("co_stewards") or []
    charter_anchor = str(data.get("charter_anchor") or "").strip()
    if co_stewards or charter_anchor:
        p_cs = doc.add_paragraph()
        p_cs.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cs.paragraph_format.space_before = Pt(4)
        p_cs.paragraph_format.space_after = Pt(2)
        if co_stewards:
            names_str = " & ".join(str(cs.get("name", "")).strip() for cs in co_stewards if cs.get("name"))
            r_cs_lbl = p_cs.add_run(f"Co-Stewards: {names_str}")
            r_cs_lbl.font.name = "Calibri"
            r_cs_lbl.font.size = Pt(9.5)
            r_cs_lbl.font.bold = True
            r_cs_lbl.font.color.rgb = forest_rgb
        if charter_anchor:
            p_anc = doc.add_paragraph()
            p_anc.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_anc.paragraph_format.space_before = Pt(1)
            p_anc.paragraph_format.space_after = Pt(4)
            r_anc = p_anc.add_run(charter_anchor)
            r_anc.font.name = "Georgia"
            r_anc.font.size = Pt(9.5)
            r_anc.font.italic = True
            r_anc.font.color.rgb = muted_rgb

    ooa = get_order_of_authority(data)
    p_oa = doc.add_paragraph()
    p_oa.paragraph_format.space_before = Pt(8)
    p_oa.paragraph_format.space_after = Pt(2)
    r_oa = p_oa.add_run("OUR ORDER OF AUTHORITY (ABOVE THE PILLARS)")
    r_oa.font.name = "Calibri"
    r_oa.font.size = Pt(11)
    r_oa.font.bold = True
    r_oa.font.color.rgb = navy_rgb

    tbl_oa = doc.add_table(rows=1, cols=1)
    cell_oa = tbl_oa.cell(0, 0)
    _set_cell_shading(cell_oa, CREAM_HEX)
    _set_cell_margins(cell_oa, top=90, bottom=90, left=160, right=160)
    poa = cell_oa.paragraphs[0]
    poa.paragraph_format.space_after = Pt(0)
    roa1 = poa.add_run("Highest authority we answer to: ")
    roa1.font.name = "Calibri"
    roa1.font.size = Pt(9.5)
    roa1.font.bold = True
    roa1.font.color.rgb = navy_rgb
    roa2 = poa.add_run(ooa["highest_authority"])
    roa2.font.name = "Calibri"
    roa2.font.size = Pt(9.5)
    roa2.font.color.rgb = dark_rgb
    poa2 = cell_oa.add_paragraph()
    poa2.paragraph_format.space_after = Pt(0)
    roa3 = poa2.add_run("When priorities conflict: ")
    roa3.font.name = "Calibri"
    roa3.font.size = Pt(9.5)
    roa3.font.bold = True
    roa3.font.color.rgb = navy_rgb
    roa4 = poa2.add_run("  >  ".join(f"{i}. {x}" for i, x in enumerate(ooa["order"], start=1)))
    roa4.font.name = "Calibri"
    roa4.font.size = Pt(9.5)
    roa4.font.color.rgb = dark_rgb
    ooa_cfg = data.get("order_of_authority") or {}
    if isinstance(ooa_cfg, dict) and str(ooa_cfg.get("statement") or "").strip():
        poa3 = cell_oa.add_paragraph()
        poa3.paragraph_format.space_after = Pt(0)
        roa5 = poa3.add_run(str(ooa_cfg["statement"]).strip())
        roa5.font.name = "Georgia"
        roa5.font.size = Pt(9.5)
        roa5.font.italic = True
        roa5.font.color.rgb = dark_rgb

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
    legacy_model = str(data.get("legacy_model", "blended"))
    mfs = data.get("marriage_and_formation_standards") or {}
    if legacy_model == "alliance_house" or mfs:
        h_ah = doc.add_paragraph()
        h_ah.paragraph_format.space_before = Pt(12)
        h_ah.paragraph_format.space_after = Pt(4)
        ah_title = (
            "Alliance-House & Daughter-Line Legacy Covenant"
            if legacy_model == "alliance_house"
            else "Marriage Formation & Allied-Household Covenant"
        )
        r_ah = h_ah.add_run(ah_title)
        r_ah.font.name = "Georgia"
        r_ah.font.size = Pt(14)
        r_ah.font.bold = True
        r_ah.font.color.rgb = navy_rgb

        if mfs.get("core_thesis"):
            p_th = doc.add_paragraph()
            p_th.paragraph_format.space_after = Pt(6)
            r_th = p_th.add_run(str(mfs["core_thesis"]))
            r_th.font.name = "Georgia"
            r_th.font.size = Pt(10)
            r_th.font.italic = True
            r_th.font.color.rgb = dark_rgb

        for sec_label, sec_key in (
            ("Forming Children to Marry Well (Ages 4–25)", "forming_children_to_marry_well"),
            ("The In-Law Alliance Covenant", "in_law_alliance_covenant"),
            ("Stewarding New Family Formations", "family_formation_stewardship"),
            ("Multi-Surname Clan Anchors", "multi_surname_clan_anchors"),
        ):
            items = mfs.get(sec_key) or []
            if items:
                p_sl = doc.add_paragraph()
                p_sl.paragraph_format.space_before = Pt(4)
                p_sl.paragraph_format.space_after = Pt(2)
                r_sl = p_sl.add_run(sec_label)
                r_sl.font.name = "Calibri"
                r_sl.font.size = Pt(10.5)
                r_sl.font.bold = True
                r_sl.font.color.rgb = forest_rgb
                for it in items:
                    p_it = doc.add_paragraph()
                    p_it.paragraph_format.space_after = Pt(2)
                    p_it.paragraph_format.left_indent = Inches(0.2)
                    r_it = p_it.add_run(f"• {it}")
                    r_it.font.name = "Calibri"
                    r_it.font.size = Pt(9.5)
                    r_it.font.color.rgb = dark_rgb

    h_mr = doc.add_paragraph()
    h_mr.paragraph_format.space_before = Pt(10)
    h_mr.paragraph_format.space_after = Pt(4)
    r_mr = h_mr.add_run("Marriage Standards — Restraint & Duty")
    r_mr.font.name = "Georgia"
    r_mr.font.size = Pt(14)
    r_mr.font.bold = True
    r_mr.font.color.rgb = navy_rgb
    p_mr_i = doc.add_paragraph()
    p_mr_i.paragraph_format.space_after = Pt(4)
    r_mr_i = p_mr_i.add_run("How we weigh a prospective spouse, in order. This sits alongside the family's own marriage and formation standards.")
    r_mr_i.font.name = "Calibri"
    r_mr_i.font.size = Pt(9.5)
    r_mr_i.font.italic = True
    r_mr_i.font.color.rgb = muted_rgb
    for idx_mr, it in enumerate(get_marriage_restraint(data), start=1):
        p_it = doc.add_paragraph()
        p_it.paragraph_format.space_after = Pt(2)
        p_it.paragraph_format.left_indent = Inches(0.2)
        r_it = p_it.add_run(f"{idx_mr}. {it}")
        r_it.font.name = "Calibri"
        r_it.font.size = Pt(9.5)
        r_it.font.color.rgb = dark_rgb

    # v8: brief Die Well mention (kept to one short paragraph)
    dw = get_die_well(data)
    h_dw = doc.add_paragraph()
    h_dw.paragraph_format.space_before = Pt(10)
    h_dw.paragraph_format.space_after = Pt(4)
    r_dw = h_dw.add_run("Die Well")
    r_dw.font.name = "Georgia"
    r_dw.font.size = Pt(14)
    r_dw.font.bold = True
    r_dw.font.color.rgb = navy_rgb
    p_dw = doc.add_paragraph()
    p_dw.paragraph_format.space_after = Pt(4)
    r_dw2 = p_dw.add_run(dw["charter_line"])
    r_dw2.font.name = "Calibri"
    r_dw2.font.size = Pt(9.5)
    r_dw2.font.color.rgb = dark_rgb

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
        f"# {family_name} — Family Legacy Charter & Story Book",
        "",
        f"> *“{motto}”*",
        "",
        f"**Mission:** {mission}",
        "",
        "## Order of Authority (Above the Pillars)",
        "",
        f"- **Highest authority we answer to:** {ooa['highest_authority']}",
        "- **When priorities conflict:** " + "  >  ".join(f"{i}. {x}" for i, x in enumerate(ooa["order"], start=1)),
    ]
    if isinstance(ooa_cfg, dict) and str(ooa_cfg.get("statement") or "").strip():
        md_lines.append(f"- {str(ooa_cfg['statement']).strip()}")
    md_lines.extend([
        "",
        "## Core Pillars & Shared Standards",
        "",
        "| Pillar | Core Standard | Weekly Practice | Annual Tradition |",
        "|---|---|---|---|",
    ])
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

    if legacy_model == "alliance_house" or mfs:
        ah_md_title = (
            "## Alliance-House & Daughter-Line Legacy Covenant"
            if legacy_model == "alliance_house"
            else "## Marriage Formation & Allied-Household Covenant"
        )
        md_lines.extend([ah_md_title, ""])
        if mfs.get("core_thesis"):
            md_lines.extend([f"> *{mfs['core_thesis']}*", ""])
        for sec_label, sec_key in (
            ("Forming Children to Marry Well (Ages 4–25)", "forming_children_to_marry_well"),
            ("The In-Law Alliance Covenant", "in_law_alliance_covenant"),
            ("Stewarding New Family Formations", "family_formation_stewardship"),
            ("Multi-Surname Clan Anchors", "multi_surname_clan_anchors"),
        ):
            items = mfs.get(sec_key) or []
            if items:
                md_lines.append(f"### {sec_label}")
                for it in items:
                    md_lines.append(f"- {it}")
                md_lines.append("")

    md_lines.extend(["## Marriage Standards — Restraint & Duty", ""])
    for idx_mr, it in enumerate(get_marriage_restraint(data), start=1):
        md_lines.append(f"{idx_mr}. {it}")
    md_lines.append("")

    md_lines.extend(["## Die Well", "", get_die_well(data)["charter_line"], ""])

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

# ---------------------------------------------------------------------------
# Deliverable 5 (v3): Annual House Book (.docx) & 3-Layer Portable Archive
# ---------------------------------------------------------------------------
def build_house_book_docx(
    data: Dict[str, Any],
    docx_path: Path,
    as_of: date,
    chronicle_year: int,
) -> None:
    """Build a print-ready Annual House Book (.docx) suitable for PDF/A & binding."""
    family_name = data["family_name"]
    motto = data["motto"]
    co_stewards = data.get("co_stewards") or []
    charter_anchor = str(data.get("charter_anchor") or "").strip()
    chronicle_entries = data.get("chronicle_entries") or []
    collapse_ledger = data.get("collapse_ledger") or []
    drift_audit = data.get("drift_audit") or {}
    non_neg = data.get("non_negotiable_dates") or []
    guardrails = data.get("verification_guardrails") or []
    legacy_model = str(data.get("legacy_model", "blended"))
    mfs = data.get("marriage_and_formation_standards") or {}
    allied_households = data.get("allied_households") or []
    marriage_guideposts = data.get("marriage_guideposts") or {}
    active_milestones = get_rite_milestones(legacy_model)

    navy_rgb = RGBColor(0x1B, 0x36, 0x5D)
    forest_rgb = RGBColor(0x2D, 0x5A, 0x4A)
    gold_rgb = RGBColor(0x8C, 0x6D, 0x1F)
    dark_rgb = RGBColor(0x22, 0x22, 0x22)
    muted_rgb = RGBColor(0x55, 0x55, 0x55)

    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.85)
        section.right_margin = Inches(0.85)

    p_k = doc.add_paragraph()
    p_k.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_k.paragraph_format.space_after = Pt(4)
    rk = p_k.add_run(f"ANNUAL HOUSE BOOK & CHRONICLE — {chronicle_year}")
    rk.font.name = "Calibri"
    rk.font.size = Pt(10)
    rk.font.bold = True
    rk.font.color.rgb = gold_rgb

    p_t = doc.add_paragraph()
    p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_t.paragraph_format.space_after = Pt(4)
    rt = p_t.add_run(f"The {family_name}" if not family_name.lower().startswith("the ") else family_name)
    rt.font.name = "Georgia"
    rt.font.size = Pt(24)
    rt.font.bold = True
    rt.font.color.rgb = navy_rgb

    p_m = doc.add_paragraph()
    p_m.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_m.paragraph_format.space_after = Pt(10)
    rm = p_m.add_run(f"“{motto}”")
    rm.font.name = "Georgia"
    rm.font.size = Pt(11.5)
    rm.font.italic = True
    rm.font.color.rgb = forest_rgb

    if co_stewards or charter_anchor:
        tbl_c = doc.add_table(rows=1, cols=1)
        cell_c = tbl_c.cell(0, 0)
        _set_cell_shading(cell_c, CREAM_HEX)
        _set_cell_margins(cell_c, top=100, bottom=100, left=160, right=160)
        pc = cell_c.paragraphs[0]
        pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if co_stewards:
            cs_names = " & ".join(str(cs.get("name", "")) for cs in co_stewards if cs.get("name"))
            r1 = pc.add_run(f"Co-Stewards: {cs_names}\n")
            r1.font.name = "Calibri"
            r1.font.size = Pt(10)
            r1.font.bold = True
            r1.font.color.rgb = navy_rgb
        if charter_anchor:
            r2 = pc.add_run(charter_anchor)
            r2.font.name = "Georgia"
            r2.font.size = Pt(9.5)
            r2.font.italic = True
            r2.font.color.rgb = dark_rgb

    def add_section_heading(title: str) -> None:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(title)
        r.font.name = "Georgia"
        r.font.size = Pt(13)
        r.font.bold = True
        r.font.color.rgb = navy_rgb

    add_section_heading(f"1. State of the House ({chronicle_year} Chronicle)")
    if chronicle_entries:
        for entry in chronicle_entries:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(5)
            r_dt = p.add_run(f"{entry.get('date', chronicle_year)} — [{entry.get('pillar', 'Family')}] {entry.get('title', '')}: ")
            r_dt.font.name = "Calibri"
            r_dt.font.size = Pt(10)
            r_dt.font.bold = True
            r_dt.font.color.rgb = forest_rgb
            r_nt = p.add_run(str(entry.get("notes", "")))
            r_nt.font.name = "Calibri"
            r_nt.font.size = Pt(10)
            r_nt.font.color.rgb = dark_rgb
    else:
        p = doc.add_paragraph("Record the year's milestones, answered prayers, travels, service projects, and memorable quotes here before sealing this volume.")
        p.runs[0].font.italic = True
        p.runs[0].font.color.rgb = muted_rgb

    add_section_heading("2. Non-Negotiable Annual Dates & Living Rhythms")
    if non_neg:
        tbl_d = doc.add_table(rows=1 + len(non_neg), cols=3)
        tbl_d.style = "Table Grid"
        for ci, h in enumerate(["Date / Window", "Anchor", "Pillar & Practice"]):
            c = tbl_d.cell(0, ci)
            _set_cell_shading(c, NAVY_HEX)
            _set_cell_margins(c, top=60, bottom=60, left=100, right=100)
            r = c.paragraphs[0].add_run(h)
            r.font.name = "Calibri"
            r.font.size = Pt(9.5)
            r.font.bold = True
            r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        for idx, item in enumerate(non_neg, start=1):
            row_vals = [
                str(item.get("month_day", "")),
                str(item.get("title", "")),
                f"{item.get('pillar', '')} — {item.get('notes', '')}".strip(" —"),
            ]
            for ci, v in enumerate(row_vals):
                c = tbl_d.cell(idx, ci)
                if idx % 2 == 0:
                    _set_cell_shading(c, CREAM_HEX)
                _set_cell_margins(c, top=55, bottom=55, left=100, right=100)
                r = c.paragraphs[0].add_run(v)
                r.font.name = "Calibri"
                r.font.size = Pt(9.5)
                r.font.color.rgb = dark_rgb
    else:
        doc.add_paragraph("Anchor 5 non-negotiable annual dates on the family calendar so busy years cannot erase them.")

    add_section_heading("3. The Collapse Ledger (Oscillating Family Narrative)")
    if collapse_ledger:
        for cl in collapse_ledger:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(6)
            r1 = p.add_run(f"{cl.get('year', '')} — {cl.get('title', '')}\n")
            r1.font.name = "Calibri"
            r1.font.size = Pt(10)
            r1.font.bold = True
            r1.font.color.rgb = navy_rgb
            r2 = p.add_run(
                f"Context: {cl.get('context', '')}\n"
                f"Decision Before Outcome Was Known: {cl.get('decision_before_outcome', '')}\n"
                f"Durable Lesson: {cl.get('lesson', '')}"
            )
            r2.font.name = "Calibri"
            r2.font.size = Pt(9.5)
            r2.font.color.rgb = dark_rgb
    else:
        doc.add_paragraph("Document real setbacks and the reasoning made before outcomes were known so future generations inherit honest grit, not survivor-bias myths.")

    add_section_heading(f"4. Annual 3rd-Gen Drift Audit ({drift_audit.get('year', chronicle_year)})")
    p_da = doc.add_paragraph()
    p_da.paragraph_format.space_after = Pt(6)
    for lbl, val in [
        ("Hollow Ritual Cut This Year: ", drift_audit.get("ritual_to_cut", "(Name one ritual to prune so the calendar stays real)")),
        ("Comfort Softening Our Edge: ", drift_audit.get("comfort_softening_edge", "(Name one comfort to push back against)")),
        ("Primary Focus for Next Year: ", drift_audit.get("next_year_focus", "(Set 1–2 concrete focuses for the coming year)")),
        (V7_DRIFT_QUESTION + " ", get_drift_authority_answer(data)),
    ]:
        rl = p_da.add_run(lbl)
        rl.font.name = "Calibri"
        rl.font.size = Pt(10)
        rl.font.bold = True
        rl.font.color.rgb = forest_rgb
        rv = p_da.add_run(f"{val}\n")
        rv.font.name = "Calibri"
        rv.font.size = Pt(10)
        rv.font.color.rgb = dark_rgb

    add_section_heading("5. " + family_practices.REVIEW_TITLE)
    for label, text in family_practices.annual_notes(data, as_of, chronicle_year):
        p = doc.add_paragraph()
        p.paragraph_format.keep_together = True
        p.add_run(label + "\n").bold = True
        p.add_run(text)

    mg_chapters = marriage_guideposts.get("chapters") or []
    mg_prompts = marriage_guideposts.get("courtship_interview_prompts") or []
    next_sec = 6
    if mg_chapters or mg_prompts:
        add_section_heading(f"{next_sec}. Marriage & Partnership Guideposts (Verified Chapters)")
        next_sec += 1
        if marriage_guideposts.get("intro"):
            p_mi = doc.add_paragraph(str(marriage_guideposts["intro"]))
            p_mi.paragraph_format.space_after = Pt(6)
            p_mi.runs[0].font.name = "Calibri"
            p_mi.runs[0].font.size = Pt(9.5)
            p_mi.runs[0].font.italic = True
            p_mi.runs[0].font.color.rgb = muted_rgb
        for ch in mg_chapters:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(6)
            r1 = p.add_run(f"{ch.get('era', '')} — {ch.get('title', '')}\n")
            r1.font.name = "Calibri"
            r1.font.size = Pt(10)
            r1.font.bold = True
            r1.font.color.rgb = navy_rgb
            r2 = p.add_run(f"Verified Record: {ch.get('verified_facts', '')}\n")
            r2.font.name = "Calibri"
            r2.font.size = Pt(9.5)
            r2.font.color.rgb = dark_rgb
            r3 = p.add_run(f"Guidepost for the Next Generation: {ch.get('guidepost', '')}")
            r3.font.name = "Calibri"
            r3.font.size = Pt(9.5)
            r3.font.italic = True
            r3.font.color.rgb = forest_rgb
        if mg_prompts:
            p_pr = doc.add_paragraph()
            p_pr.paragraph_format.space_before = Pt(4)
            p_pr.paragraph_format.space_after = Pt(3)
            r_ph = p_pr.add_run("Courtship & Marriage Interview Prompts (Record Together for the Archive):")
            r_ph.font.name = "Calibri"
            r_ph.font.size = Pt(9.5)
            r_ph.font.bold = True
            r_ph.font.color.rgb = navy_rgb
            for idx_p, pr in enumerate(mg_prompts, start=1):
                pp = doc.add_paragraph(f"{idx_p}. {pr}")
                pp.paragraph_format.space_after = Pt(2)
                pp.runs[0].font.name = "Calibri"
                pp.runs[0].font.size = Pt(9.5)
                pp.runs[0].font.color.rgb = dark_rgb

    if guardrails:
        add_section_heading(f"{next_sec}. Lineage Verification Guardrails (What NOT to Overclaim)")
        for g in guardrails:
            p = doc.add_paragraph(f"• {g}")
            p.paragraph_format.space_after = Pt(3)
            p.runs[0].font.name = "Calibri"
            p.runs[0].font.size = Pt(9.5)
            p.runs[0].font.color.rgb = dark_rgb

    beyond = get_beyond_household(data)
    if guardrails:
        next_sec += 1
    add_section_heading(f"{next_sec}. Beyond the Household (Local & Private)")
    p_bp = doc.add_paragraph()
    p_bp.paragraph_format.space_after = Pt(4)
    r_bp = p_bp.add_run(beyond["privacy_note"])
    r_bp.font.name = "Calibri"
    r_bp.font.size = Pt(9)
    r_bp.font.italic = True
    r_bp.font.color.rgb = muted_rgb
    for lbl_b, val_b in [
        ("Church, Civic Body, or Service Commitment: ", beyond["church_civic_or_service"]),
        ("Other Families We Serve Alongside: ", beyond["families_served_alongside"]),
        ("Shared Service Commitment: ", beyond["shared_service_commitment"]),
        *[("Practice reviewed · ", line) for line in family_practices.service_links(data, as_of, chronicle_year)],
    ]:
        p_b = doc.add_paragraph()
        p_b.paragraph_format.space_after = Pt(3)
        rb1 = p_b.add_run(lbl_b)
        rb1.font.name = "Calibri"
        rb1.font.size = Pt(10)
        rb1.font.bold = True
        rb1.font.color.rgb = forest_rgb
        rb2 = p_b.add_run(val_b)
        rb2.font.name = "Calibri"
        rb2.font.size = Pt(10)
        rb2.font.color.rgb = dark_rgb

    pq = get_purpose_questions(data)
    add_section_heading("What Do You Live For? What Would You Die For?")
    p_pq = doc.add_paragraph()
    p_pq.add_run("Revisit both questions at the annual renewal. Each person answers in their own words. No new recurring slot.\n")
    p_pq.add_run(f"What do you live for? {pq['co_stewards_live_for']}\n")
    p_pq.add_run(f"What would you die for? {pq['co_stewards_die_for']}\n")
    p_pq.add_run(f"Renewal note: {pq['renewal']}")

    p_ft = doc.add_paragraph()
    p_ft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ft.paragraph_format.space_before = Pt(14)
    rf = p_ft.add_run(f"Compiled {as_of.isoformat()} • Export to PDF/A and bind physically for 100-year archival durability (3-2-1 backup standard).")
    rf.font.name = "Calibri"
    rf.font.size = Pt(8.5)
    rf.font.italic = True
    rf.font.color.rgb = muted_rgb

    doc.save(docx_path)


def build_portable_archive(
    data: Dict[str, Any],
    archive_dir: Path,
    slug: str,
    as_of: date,
    chronicle_year: int,
    core_outputs: Dict[str, str],
) -> Dict[str, str]:
    """Export the complete 3-Layer 100-Year Portable Archive."""
    family_name = data["family_name"]
    co_stewards = data.get("co_stewards") or []
    charter_anchor = str(data.get("charter_anchor") or "").strip()
    children = data.get("children") or []
    collapse_ledger = data.get("collapse_ledger") or []
    drift_audit = data.get("drift_audit") or {}
    chronicle_entries = data.get("chronicle_entries") or []
    non_neg = data.get("non_negotiable_dates") or []
    guardrails = data.get("verification_guardrails") or []

    legacy_model = str(data.get("legacy_model", "blended"))
    mfs = data.get("marriage_and_formation_standards") or {}
    allied_households = data.get("allied_households") or []
    active_milestones = get_rite_milestones(legacy_model)

    charter_dir = archive_dir / "charter"
    rituals_dir = archive_dir / "rituals"
    chron_dir = archive_dir / "chronicle" / str(chronicle_year)
    letters_dir = chron_dir / "letters"
    lineage_dir = archive_dir / "lineage"

    for d in (charter_dir, rituals_dir, chron_dir, letters_dir, lineage_dir):
        d.mkdir(parents=True, exist_ok=True)

    handoff_path = archive_dir / "STEWARD-HANDOFF.md"
    family_practices.write_once(handoff_path, family_practices.HANDOFF)

    # 1. README-FOR-THE-NEXT-STEWARD.md
    cs_line = (
        ", ".join(f"{c.get('name', '')} ({c.get('role', 'Co-Steward')})" for c in co_stewards if c.get("name"))
        or "Family Stewards"
    )
    readme_path = archive_dir / "README-FOR-THE-NEXT-STEWARD.md"
    readme_path.write_text(
        f"""# README FOR THE NEXT STEWARD — {family_name}
*Portable 100-Year Family Archive • Compiled {as_of.isoformat()}*
*Current Co-Stewards: {cs_line}*

Welcome. If you are opening this folder ten, thirty, or a hundred years from now, it was built so you do not need any proprietary app, subscription, or cloud login to read, verify, or carry forward our family's story and standards.

## Start at the next family meal

Open [What we want to pass on](rituals/family_practices.md). Invite someone younger to lead one small part. At your next gathering, ask what they would keep or change. Save a dated note for the [House Book](chronicle/{chronicle_year}/house_book_{chronicle_year}.md). Use the [steward handoff log](STEWARD-HANDOFF.md) to check that someone else can open a backup, find a source and add their own account.

The handoff log and each household’s `OUR-HOME.md` are yours to edit. Other generated pages and workbooks are replaced on export. Keep your source JSON and sealed years backed up separately.

## How This 3-Layer Archive Is Organized
1. **Layer 1 — `charter/` (Living Constitution):** Our one-page printable Family Charter (`.md` and `.docx`). Edit rarely, only by shared stewardship consensus.
2. **Layer 2 — `rituals/` (Repeatable Playbooks):** Plain-text guides for our Rites of Passage & Age-Indexed Pace Checks, the Alliance-House & Marriage Formation Playbook (`alliance_house_and_marriage_formation.md`, legacy model: `{legacy_model}`), the Annual 3rd-Gen Drift Audit & Collapse Ledger, the Emory "Do You Know?" 20-Question Narrative Guide, and the Annual Co-Steward Retreat Agenda.
   - **v6 living-household modules:** `rituals/patrimony_and_stewardship_guide.md`, `rituals/family_prayer_and_gratitude_ledger.md`, `rituals/reading_canon_by_age.md`, `rituals/co_steward_10min_review.md`, `chronicle/{chronicle_year}/letters/sealed_letters_prompts_{chronicle_year}.md`, and `chronicle/{chronicle_year}/courtship_interview_guide.md`.
   - **v7 additions (inside existing modules, no new files):** the Order of Authority above the pillars in `charter/`; a Restraint & Duty element for each rite in `rituals/rites_of_passage_playbook.md` and for the marriage standards in `rituals/alliance_house_and_marriage_formation.md`; the Drift Audit question on the highest standard in `rituals/drift_audit_and_collapse_ledger.md`; a stated purpose and prepared steward for each patrimony entry in `rituals/patrimony_and_stewardship_guide.md`; and the local, private **Beyond the Household** section in `chronicle/{chronicle_year}/house_book_{chronicle_year}.md`.
   - **v8 addition:** `rituals/die_well.md`, a short optional **Die Well** module on living well now in light of death, spiritual preparation, reconciling relationships, preparing heirs and the handoff to the next steward, funeral or memorial wishes, and where end-of-life documents are kept (location only). The same prompts appear as Section C of the `Patrimony & Household Ledger`, and the Charter carries a brief **Die Well** mention.
   - **v9 addition:** `rituals/what_our_history_gives_the_next_generation.md` (and a `.docx` copy), a standard guide that turns verified ancestor stories and recorded hard seasons into help for the next generation: what the record shows, the lesson, a practice to carry on, the life stage where it helps, and a question or resource a child or grandchild can use, plus a by-life-stage index. Evidence grades are copied unchanged, and unwritten items stay open prompts.
3. **Layer 3 — `chronicle/{chronicle_year}/` (Append-Only Annual Chronicle):** Frozen yearly volumes (`house_book_{chronicle_year}.md` and `.docx`) plus sealed dated letters in `letters/`. Never overwrite prior years—create a new `YYYY/` folder each year.
4. **`lineage/` (Verified Genealogy & Kin Data):** Live-formula 8-tab Excel workbook (legacy tabs first: Dashboard, Standards & Traditions, Rites & Pace Tracker, Patrimony & Household Ledger; lineage kept as the supporting check), importable `.ics` heritage calendar, machine-readable `summary.json`, raw `family_data.json`, and `verification_guardrails.md`.
{('5. **`houses/` (Federated Allied Houses):** Sovereign branch folders (`houses/<branch-slug>/`) owned by each married child and their spouse—shared Mother-House trunk, sovereign household branches, 1-page Allied House induction entries, and annual 1–2 page House Book co-authorship.') if legacy_model in ('alliance_house', 'blended') else ''}

## The 3-2-1 Durability Protocol
- **3 copies** of this archive folder.
- **2 different media** (e.g., family cloud drive + encrypted local SSD/M-DISC).
- **1 physical printed copy** (convert `charter/*.docx` and `chronicle/{chronicle_year}/house_book_{chronicle_year}.docx` to PDF/A and bind once a year).

## One Rule to Keep It Alive
Do not let this become a museum. Review the Charter once a year, cut any ritual that has grown hollow, record honest setbacks alongside victories, and pass this folder intact to the next generation.
""",
        encoding="utf-8",
    )

    # 2. Layer 1: charter/
    charter_md_dest = charter_dir / f"{slug}_family_charter.md"
    charter_docx_dest = charter_dir / f"{slug}_family_charter.docx"
    shutil.copy2(core_outputs["charter_md"], charter_md_dest)
    shutil.copy2(core_outputs["charter_docx"], charter_docx_dest)

    # 3. Layer 2: rituals/
    practice_path = rituals_dir / "family_practices.md"
    shutil.copy2(core_outputs["family_practices_md"], practice_path)
    child_lines = []
    if children:
        child_lines.append("## Active Household Milestone Schedule")
        for ch in children:
            cname = ch.get("name", "Child")
            by = ch.get("birth_year")
            age_now = (as_of.year - int(by)) if by is not None else "?"
            child_lines.append(f"- **{cname}** (b. {by}, age ~{age_now} as of {as_of.year})")
            if by is not None:
                by_i = int(by)
                child_lines.append(
                    f"  - Age 7 ({by_i+7}) • Age 12 ({by_i+12}) • Age 16 ({by_i+16}) • Age 18 ({by_i+18}) • Age 21 ({by_i+21}) • Age 25 ({by_i+25}) • Age 30 ({by_i+30})"
                )
    else:
        child_lines.append("## Active Household Milestone Schedule\nAdd `children: [{name, birth_year}]` to your family JSON to generate personalized target years.")

    rites_md = rituals_dir / "rites_of_passage_playbook.md"
    rites_md.write_text(
        f"""# {family_name} — Rites of Passage & Age-Indexed Pace Checks

> *"Culture survives Generation 2 and Generation 3 through embodied rituals, clear standards, and earned rites of passage—never abstract slogans."*

{chr(10).join(child_lines)}

## Standard Age-Tiered Milestones
"""
        + "\n".join(f"- **Age {a} — {t}:** {f}" for a, t, f in active_milestones)
        + """

## Restraint & Duty at Each Rite (v7)
Each rite pairs its achievement with a test of restraint and duty. Standing is shown by what a person will give up or carry, not only by what they achieve.

"""
        + "\n".join(f"- **Age {a} — {t}:** {get_rite_restraint(data, a)}" for a, t, f in active_milestones)
        + """

## Age-Indexed Pace Check Worksheet (Ages 13, 16, 18, 21, 25, 30)
Pick one documented historical figure whose full life is settled—failures and flaws included—and answer in one page:
1. **Context & Output:** What had this person built, endured, or taken responsibility for by my current age?
2. **Tolerance for Discomfort:** Where did they choose duty over comfort?
3. **One Strength to Adopt:** What specific habit or standard will I practice this year?
4. **One Blind Spot to Avoid:** Where did they fail, and what guardrail protects me from the same error?

## The Family Toast Standard
At every major birthday, holiday, or send-off, give a real **2-minute spoken toast**:
- **One concrete story** (specific, not generic praise).
- **One blessing or charge** for the year ahead.
- **Zero clichés.**

## Marriage Discernment & Family-Formation Checkpoints (Ages 16–25)
- **Age 16:** Plainspoken conversation on spouse-vetting standards (character under pressure, work ethic, treatment of family, alignment with our Core Pillars).
- **Age 18:** Household readiness & stewardship briefing—how a healthy marriage and home operate day-to-day.
- **Age 21:** Pre-marriage & In-Law Alliance readiness—how to honor a new spouse's household leadership while keeping extended-family ties warm.
- **Age 25:** Allied Household Launch—stewarding a new family formation without entitlement, contributing to the Annual House Book, and uniting cousins across surnames.
"""
        + "\n"
        + "\n".join(purpose_question_lines(data, "rites"))
        + "\n",
        encoding="utf-8",
    )

    # 3b. Alliance-House & Marriage Formation Playbook (v5 — Mission-Command & Federated Alliance-House OS)
    model_labels = {
        "alliance_house": "Alliance-House / Daughter-Line Legacy (Multi-Surname Family Formations)",
        "patrilineal": "Patrilineal Legacy (Surname Continuity + Allied In-Law Integration)",
        "blended": "Blended Legacy (Multi-Branch & Multi-Surname Family Formations)",
    }
    model_label = model_labels.get(legacy_model, model_labels["blended"])
    default_thesis = {
        "alliance_house": (
            f"When a family raises daughters and the {family_name} surname is unlikely to carry through the male line, "
            "the center of gravity of 100-year legacy shifts deliberately: success is measured by Mission-Command "
            "stewardship—forming faithful, high-agency daughters who marry extraordinarily well, welcoming their "
            "husbands as sovereign allies, and uniting thriving multi-surname households around one magnetic Mother-House."
        ),
        "patrilineal": (
            f"Even where the {family_name} surname continues, legacy fails whenever spouses are treated as outsiders "
            "or heirs are unprepared for marriage and household leadership. Every child—son or daughter—is formed to "
            "marry well, honor their new household, and keep cousins united across branches."
        ),
        "blended": (
            f"Durable 100-year families outgrow any single surname. The {family_name} measures generational success by "
            "forming sons and daughters to marry extraordinarily well, welcoming sons-in-law and daughters-in-law as "
            "sovereign allies, and uniting multi-surname cousins around one living Charter and Mother-House table."
        ),
    }[legacy_model]

    default_mission_command = [
        "**Commander's Intent over SOPs (*Auftragstaktik*):** The Mother-House transmits the non-negotiable end state and *why* it matters (faith, character, solvency, loyalty), never household-level playbooks. Each married couple owns the *how*—their own rhythms, budget, church, and schooling.",
        "**Standardize the Seams, Not the Units:** Keep family-wide rules tiny and explicit: 1–2 non-negotiable annual anchor gatherings, a clear mutual-aid threshold (real crisis vs. normal friction, with zero strings), and a shared rule for handling disagreements directly. Everything inside each home stays sovereign.",
        "**Pull-Based Reserves, Never Standing Oversight:** Eliminate routine reporting and approval gates while holding strategic reserves—capital, counsel, institutional memory, land, or hands-on help during births and crises—committed *on pull* when a household asks or hits a decisive moment.",
        "**Subsidiarity & Rotating 60-Minute Annual Clan Council:** During the annual Clan Gathering, cover only 3 shared decisions: next year's gathering dates, 1 joint Service project across allied houses, and that year's House Book submissions. Rotate the planning lead among married couples.",
    ]
    default_anchor_calendar = [
        "**Cede contested holidays early:** In-law friction almost always starts over Thanksgiving/Christmas turf wars. Explicitly free each married couple to alternate or spend major holidays with their spouse's family without guilt.",
        "**Own 1–2 non-competing, magnetic anchors:** Lock one fixed annual Clan Gathering (3–4 days every summer/fall, scheduled 12 months out) plus one off-cycle holiday anchor (e.g., New Year's weekend or a dedicated December feast).",
        "**Absorb the friction:** The Mother-House carries hosting logistics, cost, and kid-friendly setup so showing up feels like relief, not obligation. Make it magnetic, never mandatory.",
    ]
    default_forming = [
        "**Model Marriage Now:** Visible pursuit and priority between parents (warm greeting first, real dates, speaking with admiration), humble repair in front of children, standing 1-on-1 parent-child dates, and a magnetic dinner table their friends love coming to.",
        "**Parent-Child Stage Rites (Ages 7–21):** Ages 7–11 annual adventure + stories of duty; Ages 12–13 Threshold Trip (real physical challenge, formal dinner, keepsake, written **Five-Point Character Standard**: submits to God/a higher standard, works hard & builds something real, keeps their word when it costs them, respects parents & elders, makes their spouse steadier & braver); Ages 15–17 **The Doorstep Filter** (comes to the front door, shakes hands, looks parents in the eye, states the plan, returns on time—filtering for spine, not policing); Ages 18–21 peer-to-peer counsel judging trajectory and fruit.",
        "**The 7 Character Pressure-Tests (Structure, Not Surface):** (1) *Collapse Test* (how they act when plans break, money gets tight, or they are publicly wrong), (2) *Age-Indexed Pace Check* (output and ownership at their exact age vs. serious peers), (3) *Unglamorous Work Test* (hauling gear and serving unseen without fishing for credit), (4) *Pushback & Hierarchy Test* (treatment of people with no leverage + calm response to direct Socratic pushback), (5) *Spine Test* (real cost already paid for a fixed principle), (6) *Small-Obligation & Correction Audit* (punctuality, kept promises, debt, taking correction without resentment), (7) *The Blind-Spot Guard* (vet for a sovereign ally, never a clone or deferential protégé).",
    ]
    default_inlaw = [
        "**Phase 1 — Vetting in Real Friction & The 4-Question Blessing Sit-Down:** Test on a hike, workday, or trip, then ask four direct questions: (1) What is your vision for the home you want to build together? (2) How do you handle conflict and money? (3) Who are the older mentors who hold you accountable? (4) What do you need from us to succeed?",
        "**Phase 2 — The Clean Hand-Off & Three Restraints:** Make the transfer explicit at the wedding (*'Your new household is sovereign; our house is your ally, never your rival'*), backed by **(1) No triangulation** (*'Have you told your spouse that directly?'*), **(2) Counsel only when asked** (barring true moral or safety harm), and **(3) Generosity with zero strings**.",
        "**Phase 3 — Day-One Standing & Multi-Household Clan Rhythm:** Formally induct each in-law's family story into the Chronicle with a 1-page Allied House entry and welcome toast; have each married household co-author 1–2 pages of the annual House Book; hold one informal, low-ego annual Men's/In-Law Alliance dinner or outing.",
    ]
    default_stewardship = [
        "**Patrimony over entitlement:** Help young couples launch strong by tying any housing, capital, or mentorship support to demonstrated stewardship and the Household Ledger—never unstructured liquid-cash drift.",
        "**Invest in formation early** (character, vocation, pre-marital counsel, practical household skills) rather than waiting for an estate transfer late in life.",
    ]
    default_civic = [
        "**Check the Record, Not the Rumor (Primary-Source Habit):** Young children inspect one original document together; teens read one primary local ordinance or meeting minutes before an election and give a 2-minute dinner briefing; adult allied households verify primary records before donating, endorsing, or speaking out.",
        "**Own Your Precinct, Not National Noise (One Local Duty Per Household):** Young children walk the neighborhood with a civic eye; teens attend at least 1 local council or board meeting a year in person; each adult allied household owns one tangible local lane (precinct role, local board, neighborhood association, voter turnout) and swaps playbooks across allied houses.",
        "**Calm Courage Under Fire (Steady Leadership Without Cynicism):** Young children speak up fairly without losing temper or name-calling; teens practice a factual 3-minute public position and skip online comment fights; adult allied households verify the math, protect family privacy, and quietly back whichever allied house is taking public heat for doing the right thing.",
    ]
    default_clan = [
        f"**Federated Archive (Shared Trunk, Sovereign Branches):** Keep the shared {family_name} Mother-House trunk alongside sovereign `houses/<branch-slug>/` folders owned by each married child and their spouse on day one.",
        f"**Multi-Surname Continuity:** Preserve the {family_name} heritage across new surnames—encourage the family surname as a middle name for grandchildren where welcomed, never demanded.",
        "**Shared Annual Chronicle:** Unite cousins across surnames through the Non-Competing Annual Clan Gathering, the co-authored Annual House Book, and the family's portable digital archive.",
    ]

    thesis_txt = str(mfs.get("core_thesis") or default_thesis)
    mc_items = mfs.get("mission_command_governance") or default_mission_command
    cal_items = mfs.get("non_competing_anchor_calendar") or default_anchor_calendar
    forming_items = mfs.get("forming_children_to_marry_well") or default_forming
    inlaw_items = mfs.get("in_law_alliance_covenant") or default_inlaw
    steward_items = mfs.get("family_formation_stewardship") or default_stewardship
    civic_items = mfs.get("civic_stewardship_habits") or default_civic
    clan_items = mfs.get("multi_surname_clan_anchors") or default_clan

    ah_rows = []
    if allied_households:
        ah_rows.append("| Household / Branch | Couple / Child | Surname | Status | Target / Launch Year | Branch Folder | Notes |")
        ah_rows.append("|---|---|---|---|---|---|---|")
        for idx_hh, hh in enumerate(allied_households, start=1):
            hh_slug = slugify(str(hh.get("slug") or hh.get("household_name") or f"branch-{idx_hh}"))
            branch_ref = f"`houses/{hh_slug}/`" if legacy_model in ("alliance_house", "blended") else "—"
            ah_rows.append(
                f"| {hh.get('household_name', '')} | {hh.get('branch_couple', '')} | "
                f"{hh.get('surname', 'TBD')} | {hh.get('status', 'Future Formation')} | "
                f"{hh.get('launch_year', 'TBD')} | {branch_ref} | {hh.get('notes', '')} |"
            )
    else:
        ah_rows.append("_No allied households recorded yet. Add `allied_households` entries in your family JSON as children prepare for or launch new family formations._")

    alliance_md = rituals_dir / "alliance_house_and_marriage_formation.md"
    alliance_md.write_text(
        f"""# {family_name} — Mission-Command & Alliance-House Formation Playbook (v5)
*Legacy Model: {model_label}*

> *"{thesis_txt}"*

## 1. Mission-Command Family Governance (*Auftragstaktik* & Subsidiarity)
"""
        + "\n".join(f"- {item}" for item in mc_items)
        + """

## 2. The Non-Competing Anchor Calendar (Pull, Never Pull-Rank)
"""
        + "\n".join(f"- {item}" for item in cal_items)
        + """

## 3. Forming Children to Marry Well & The 7 Character Pressure-Tests (Ages 4–25)
"""
        + "\n".join(f"- {item}" for item in forming_items)
        + """

## 4. The In-Law Alliance Covenant ("The Clean Hand-Off" & Three Restraints)
"""
        + "\n".join(f"- {item}" for item in inlaw_items)
        + """

## 5. Stewarding New Family Formations (Patrimony Over Entitlement)
"""
        + "\n".join(f"- {item}" for item in steward_items)
        + """

## 6. Age-Tiered Civic Stewardship Habits
"""
        + "\n".join(f"- {item}" for item in civic_items)
        + """

## 7. Historical Daughter-Line / Alliance-House Case Studies & Fatal Blind Spots
- **Roman *gens* (Scipio/Cornelia; Augustus & Agrippa):** Treated a daughter's marriage as a strategic alliance between houses—Cornelia (daughter of Scipio Africanus) transmitted Scipionic discipline into the Gracchus line, and Augustus allied with his ablest lieutenant Marcus Agrippa through his only biological child, Julia. *Fatal blind spot:* treating daughters as political pawns without their buy-in or moral formation (Augustus forcing Julia through dynastic marriages ended in her exile in 2 BC).
- **Japanese *mukoyōshi* (adult son-in-law adoption — e.g., Suzuki's Osamu Suzuki, Toyota's Risaburo Toyoda, and multi-century firms like Kikkoman):** Deliberately selected and allied with a high-caliber son-in-law on character, work ethic, and stewardship first. *Fatal blind spot:* turning the son-in-law into a subordinate employee rather than a sovereign head of his own household.
- **Maria Theresa (Habsburg-Lorraine) & Earlier Spanish Habsburgs:** Maria Theresa (1717–1780) used marriages and disciplined written correspondence (notably with Marie Antoinette) to transmit statecraft and duty across allied houses. *Fatal blind spot:* optimizing for dynastic prestige and geopolitical treaties over personal compatibility and local resilience—just as the earlier Spanish Habsburgs' closed consolidation had culminated in Charles II of Spain's collapse in 1700.
- **George Washington & the Adams Line:** Washington had no biological children yet transmitted his civic standard through his Custis step-family and younger officers; Abigail Adams modeled how a strong maternal culture-bearer sets the intellectual and moral floor of a house. *Fatal blind spot:* letting a towering founder's shadow crush the next generation's agency (several Adams sons struggled or died young under crushing expectations).

## 8. Multi-Surname Clan Anchors & Federated Archive
"""
        + "\n".join(f"- {item}" for item in clan_items)
        + """

## 9. Allied Households & Family Formations Registry
"""
        + "\n".join(ah_rows)
        + """

## 10. Marriage Standards — Restraint & Duty (v7)
How a prospective spouse is weighed, in order:

"""
        + "\n".join(f"{i}. {item}" for i, item in enumerate(get_marriage_restraint(data), start=1))
        + "\n",
        encoding="utf-8",
    )

    # 3b-ii. Federated Allied Houses Archive Scaffold (v5 — when legacy_model is alliance_house or blended)
    allied_houses_readme_path: Optional[Path] = None
    allied_house_dirs: List[str] = []
    if legacy_model in ("alliance_house", "blended"):
        houses_dir = archive_dir / "houses"
        houses_dir.mkdir(parents=True, exist_ok=True)
        allied_houses_readme_path = houses_dir / "README-ALLIED-HOUSES.md"
        branch_links = []
        for idx_hh, hh in enumerate(allied_households, start=1):
            hh_name = str(hh.get("household_name") or f"Allied Branch {idx_hh}")
            hh_couple = str(hh.get("branch_couple") or "Future Couple")
            hh_surname = str(hh.get("surname") or "TBD")
            hh_status = str(hh.get("status") or "Future Formation")
            hh_launch = str(hh.get("launch_year") or "TBD")
            hh_notes = str(hh.get("notes") or "")
            hh_slug = slugify(str(hh.get("slug") or hh_name))
            b_dir = houses_dir / hh_slug
            b_dir.mkdir(parents=True, exist_ok=True)
            family_practices.write_once(b_dir / "OUR-HOME.md", family_practices.HOUSEHOLD)
            allied_house_dirs.append(str(b_dir))
            branch_links.append(f"- [`{hh_slug}/`](./{hh_slug}/README.md) — **{hh_name}** ({hh_couple} • Surname: {hh_surname} • Status: {hh_status})")
            (b_dir / "README.md").write_text(
                f"""# {hh_name} — Sovereign Allied Branch

- **Couple / Stewards:** {hh_couple}
- **Branch Surname:** {hh_surname}
- **Status:** {hh_status}
- **Target / Launch Year:** {hh_launch}
- **Notes:** {hh_notes or "Sovereign household branch federated with the Mother-House trunk."}

Use [What we choose for our home](OUR-HOME.md) to decide what to keep from each side and what to begin together. The household writes this page when it is ready.

## Sovereignty & Mission-Command Rule
This folder belongs 100% to **{hh_couple}**. The Mother-House provides shared memory, hospitality, and pull-based reserves, never oversight or household micromanagement.

## 1. Day-One Allied House Induction Entry (1 Page)
When this household launches, record a 1-page induction entry for the shared Chronicle:
- **Spouse's Family Heritage & Story:** Where they come from, key ancestors, and the standards their family brings into the alliance.
- **Wedding Welcome Toast:** The spoken blessing and clean hand-off welcoming this new sovereign house.
- **Household Charter Highlights:** The unique local traditions, church, and rhythms this couple establishes.

## 2. Annual House Book Co-Authorship (1–2 Pages / Year)
Each year ahead of the Annual Clan Gathering, drop 1–2 pages (plain `.md`, photos, or PDF) here for inclusion in the printed Annual House Book:
- Top 3 milestones or answered prayers from this household's year.
- One honest lesson or setback navigated together.
- One memorable quote or story from the kids.
""",
                encoding="utf-8",
            )

        allied_houses_readme_path.write_text(
            f"""# {family_name} — Federated Allied Houses (Shared Trunk, Sovereign Branches)

## Architecture
- **Shared Trunk (Root Archive):** Carries the Mother-House 5 Pillars, Charter, shared blessings, verified lineage, and the Annual Clan Chronicle.
- **Sovereign Branches (`houses/<branch-slug>/`):** Owned 100% by each married child and their spouse from day one. Men and women protect institutions where they have real respect and authorship, never where they feel absorbed.

## Three Operating Commitments
1. **Day-One Standing:** Upon marriage, formally induct the spouse's family story into the Chronicle with a 1-page Allied House entry and a spoken welcome toast.
2. **Annual Co-Authorship:** Each married household co-authors 1–2 pages of the annual printed House Book.
3. **Subsidiarity & Rotating 60-Minute Clan Council:** Each household is 100% sovereign over its own home, church, parenting, and finances. Once a year during the Non-Competing Annual Clan Gathering, all allied households meet for 60 minutes to decide only three things: next year's gathering dates, one joint Service project, and that year's House Book submissions.

## Configured Allied Branches
"""
            + ("\n".join(branch_links) if branch_links else "_Add `allied_households` entries to your family JSON to scaffold sovereign branch folders automatically._")
            + "\n",
            encoding="utf-8",
        )

    cl_blocks = []
    if collapse_ledger:
        for cl in collapse_ledger:
            cl_blocks.append(
                f"### {cl.get('year', '')} — {cl.get('title', '')}\n"
                f"- **Context:** {cl.get('context', '')}\n"
                f"- **Decision Before Outcome Was Known:** {cl.get('decision_before_outcome', '')}\n"
                f"- **Durable Lesson:** {cl.get('lesson', '')}\n"
            )
    else:
        cl_blocks.append("_No Collapse Ledger entries recorded yet. Add setbacks and hard calls honestly so Gen 2 & Gen 3 inherit real judgment._\n")

    drift_md = rituals_dir / "drift_audit_and_collapse_ledger.md"
    drift_md.write_text(
        f"""# {family_name} — Annual 3rd-Gen Drift Audit & Collapse Ledger

## Annual 3rd-Gen Drift Audit ({drift_audit.get('year', chronicle_year)})
Before the next gathering, take turns naming the decisions each of you makes in work, hospitality, worship, teaching and care. Where is one of you carrying too much? Invite another household to say which responsibility it wants to share or change. Let it decide.

Open [What we want to pass on](family_practices.md) together. Ask the youngest person who led a practice what they would change. Put their own words in the House Book with permission. Check the [steward handoff log](../STEWARD-HANDOFF.md) for anything another person could not find or open.

1. **Five Capitals Check (1–5 each):** Human (health/character) • Intellectual (lessons transferred) • Social (family trust & community standing) • Spiritual/Legacy (shared mission) • Financial (serving the first four).
2. **One Hollow Ritual Cut This Year:** {drift_audit.get('ritual_to_cut', 'TBD')}
3. **One Current Comfort Softening Our Edge:** {drift_audit.get('comfort_softening_edge', 'TBD')}
4. **Primary Focus for Next Year:** {drift_audit.get('next_year_focus', 'TBD')}
5. **{V7_DRIFT_QUESTION}** {get_drift_authority_answer(data)}

---

## The Collapse Ledger (Oscillating Family Narrative)
*Document setbacks, hard choices, and reasoning **before** outcomes were known. Never replace honest grit with fragile hagiography.*

{chr(10).join(cl_blocks)}""",
        encoding="utf-8",
    )
    drift_md.write_text(drift_md.read_text(encoding="utf-8").rstrip() + "\n\n" + "\n".join(purpose_question_lines(data, "renewal")) + "\n", encoding="utf-8")

    dyk_md = rituals_dir / "do_you_know_20_questions.md"
    dyk_md.write_text(
        f"""# {family_name} — "Do You Know?" 20-Question Family Narrative Audit

*Based on the Emory University Family Narratives Project (Marshall Duke & Robyn Fivush).*
> **Rule:** Never turn this into a pop quiz. The **process of telling honest, oscillating family stories**—highs, setbacks, loyalty, and rebuilding—around the dinner table is what builds deep resilience.

1. Do you know how your parents met?
2. Do you know where your mother grew up?
3. Do you know where your father grew up?
4. Do you know where some of your grandparents grew up?
5. Do you know where some of your grandparents met?
6. Do you know where your parents were married?
7. Do you know what went on when you were being born?
8. Do you know the source of your name?
9. Do you know some things about what happened when your siblings were being born?
10. Do you know which person in the family you look most like?
11. Do you know which person in the family you act most like?
12. Do you know some of the illnesses and injuries that your parents experienced when they were younger?
13. Do you know some of the lessons that your parents learned from good or bad experiences?
14. Do you know some things that happened to your mom or dad when they were in school?
15. Do you know the national background of your family?
16. Do you know some of the jobs that your parents had when they were young?
17. Do you know some awards that your parents received when they were young?
18. Do you know the names of the schools that your mom went to?
19. Do you know the names of the schools that your dad went to?
20. Do you know about a relative whose face "froze" in a grumpy position because they did not smile enough—or a favorite funny family story?
""",
        encoding="utf-8",
    )

    cs_section = "\n".join(
        f"- **{c.get('name', '')}** ({c.get('role', 'Co-Steward')}): {c.get('voice_focus', 'Shared stewardship')}"
        for c in co_stewards
    ) or "- Equal co-stewardship across both partners / household leads."
    retreat_md = rituals_dir / "co_steward_retreat_agenda.md"
    retreat_md.write_text(
        f"""# {family_name} — Annual Co-Steward Retreat Agenda (2–3 Nights)

## Co-Stewards
{cs_section}

## Covenant Anchor
{charter_anchor or 'Align in private, speak as one. Marriage and shared stewardship come ahead of rules, calendars, or finances.'}

## The 70/30 Rule
- **70% Rest, Reconnection & Gratitude:** One grounded, unhurried place—no hotel-hopping, no hurried logistics.
- **30% Stewardship Session (One Unhurried Morning):**
  1. Read the one-page Family Charter aloud—keep what is true, prune what is stale.
  2. Run the **Annual 3rd-Gen Drift Audit** (cut 1 hollow ritual; name 1 comfort softening our edge).
  3. Review the year's **House Book** entries and **Collapse Ledger**.
  4. Lock the **5 Non-Negotiable Annual Dates** onto next year's calendar.
  5. Write **Annual Sealed Letters** (one to each other, one to each child) and place them in `chronicle/{chronicle_year}/letters/`.

## Guilt-Free Monthly Capture Routine (15 Minutes)
Once a month, capture 3 light items (skip cleanly with zero guilt if a month is slammed):
1. One tradition, service, or civic action to lock on the calendar.
2. One real family story, quote, or answered prayer for the Chronicle.
3. One honest win or hard lesson learned.
""",
        encoding="utf-8",
    )

    # 4. Layer 3: chronicle/<YYYY>/
    hb_md_path = chron_dir / f"house_book_{chronicle_year}.md"
    hb_docx_path = chron_dir / f"house_book_{chronicle_year}.docx"

    chron_lines = [
        f"# {family_name} — Annual House Book ({chronicle_year})",
        f"*Compiled {as_of.isoformat()} • Motto: “{data['motto']}”*",
        "",
    ]
    if charter_anchor:
        chron_lines.extend([f"> {charter_anchor}", ""])
    chron_lines.append(f"## {chronicle_year} Chronicle Highlights")
    if chronicle_entries:
        for e in chronicle_entries:
            chron_lines.append(f"- **{e.get('date', chronicle_year)} [{e.get('pillar', 'Family')}] — {e.get('title', '')}:** {e.get('notes', '')}")
    else:
        chron_lines.append("- _(Add your year's highlights, trips, service milestones, and family quotes here.)_")
    chron_lines.extend(["", "## Five Non-Negotiable Annual Dates"])
    if non_neg:
        for n in non_neg:
            chron_lines.append(f"- **{n.get('month_day', '')} — {n.get('title', '')}** ({n.get('pillar', '')}): {n.get('notes', '')}")
    else:
        chron_lines.append("- _(Define your 5 non-negotiable annual dates.)_")
    mg_data = data.get("marriage_guideposts") or {}
    mg_chaps = mg_data.get("chapters") or []
    mg_pr = mg_data.get("courtship_interview_prompts") or []
    if mg_chaps or mg_pr:
        chron_lines.extend(["", "## Marriage & Partnership Guideposts (Verified Chapters)"])
        if mg_data.get("intro"):
            chron_lines.append(f"*{mg_data['intro']}*")
        for ch in mg_chaps:
            chron_lines.append(f"### {ch.get('era', '')} — {ch.get('title', '')}")
            chron_lines.append(f"- **Verified Record:** {ch.get('verified_facts', '')}")
            chron_lines.append(f"- **Guidepost:** {ch.get('guidepost', '')}")
        if mg_pr:
            chron_lines.append("### Courtship & Marriage Interview Prompts")
            for idx_p, pr in enumerate(mg_pr, start=1):
                chron_lines.append(f"{idx_p}. {pr}")

    chron_lines.extend([
        "",
        f"## Annual Drift Audit ({drift_audit.get('year', chronicle_year)})",
        f"- **Hollow Ritual Cut:** {drift_audit.get('ritual_to_cut', 'TBD')}",
        f"- **Comfort Softening Our Edge:** {drift_audit.get('comfort_softening_edge', 'TBD')}",
        f"- **Next Year Focus:** {drift_audit.get('next_year_focus', 'TBD')}",
        f"- **{V7_DRIFT_QUESTION}** {get_drift_authority_answer(data)}",
    ])
    chron_lines.extend(["", f"## {family_practices.REVIEW_TITLE}", ""])
    for label, text in family_practices.annual_notes(data, as_of, chronicle_year):
        chron_lines.append(f"- **{label}** — {text}")
    beyond_md = get_beyond_household(data)
    chron_lines.extend([
        "",
        "## Beyond the Household (Local & Private)",
        f"*{beyond_md['privacy_note']}*",
        f"- **Church, Civic Body, or Service Commitment:** {beyond_md['church_civic_or_service']}",
        f"- **Other Families We Serve Alongside:** {beyond_md['families_served_alongside']}",
        f"- **Shared Service Commitment:** {beyond_md['shared_service_commitment']}",
        *[f"- **Practice reviewed** · {line}" for line in family_practices.service_links(data, as_of, chronicle_year)],
        "",
        "## What Do You Live For? What Would You Die For?",
        "Revisit both questions at the annual renewal. Each person answers in their own words. No new recurring slot.",
        f"- **What do you live for?** {get_purpose_questions(data)['co_stewards_live_for']}",
        f"- **What would you die for?** {get_purpose_questions(data)['co_stewards_die_for']}",
        f"- **Renewal note:** {get_purpose_questions(data)['renewal']}",
        "",
        "## Sealed Letters",
        f"Store dated annual letters from co-stewards to each other and each child in `chronicle/{chronicle_year}/letters/`.",
    ])
    hb_md_path.write_text("\n".join(chron_lines) + "\n", encoding="utf-8")
    build_house_book_docx(data, hb_docx_path, as_of, chronicle_year)

    letters_readme = letters_dir / "README.md"
    letters_readme.write_text(
        f"# Sealed Annual Letters — {chronicle_year}\n\n"
        "Place dated annual letters here (plain .md, .txt, or PDF/A):\n"
        "- YYYY-MM-DD_co_stewards.md — Letter between spouses/co-stewards.\n"
        "- YYYY-MM-DD_child_name.md — Annual letter to each child, handed over at Age 18/21.\n",
        encoding="utf-8",
    )

    # 4b. v6 Clean-Room Stewardship, Prayer, Reading Canon, Co-Steward Review, Sealed Letters & Courtship Guide
    pat_md = rituals_dir / "patrimony_and_stewardship_guide.md"
    pat_md.write_text(
        f"""# {family_name} — Patrimony & Multi-Generational Household Stewardship Guide

> *Planning & stewardship framework only — NOT legal, tax, or estate-planning advice. Consult a qualified estate attorney and CPA before executing legal instruments.*

## 1. Core Stewardship Principle (Patrimony Over Liquid-Cash Drift)
- **Reject single-generation consumption:** Durable families steward resources across generations rather than burning them down or leaving unstructured liquid windfalls that invite drift.
- **Favor productive, durable patrimony:** Real assets, family enterprises, and a hospitality-capable Mother-House teach responsibility and anchor gatherings far better than passive cash distributions.
- **Personal, local charity over impersonal philanthropy:** Practice direct, relational generosity toward neighbors, local church, and known communities rather than outsourcing charity to distant bureaucracies.
- **Holistic formation over test-score meritocracy:** Measure heirs by faith, character, work ethic, health, and stewardship—never merely credentials.

## 2. Reconciling "Tie Help to Stewardship" with "Generosity With Zero Strings"
The tension between wanting to reward stewardship and refusing to control married adult children is resolved by **deciding the mode and purpose up front**, never using money as post-hoc leverage:

1. **Mode 1 — Clean Gift (Purpose Decided Up Front, Zero Strings After):**
   - Co-stewards decide privately *why* they are giving (e.g., first-home seed, birth of a child, crisis reserve) and confirm the couple's readiness *before* offering.
   - Once given, the gift is 100% clean: zero veto over their house, church, budget, or career, and zero emotional IOUs.
2. **Mode 2 — Arm's-Length Deal (Written Terms, Mutual Dignity):**
   - Any business investment, loan, or co-owned property uses a plain written agreement (terms, governance, repayment/equity, exit) so business accountability stays cleanly separate from family affection.
3. **Mode 3 — Shared Mother-House Patrimony (Mother-House Owned & Hosted):**
   - Assets owned and maintained outright by the Mother-House (e.g., gathering home, land, annual Clan Gathering hosting) bless every allied branch without transferring management burdens or creating sibling/in-law turf wars.

## 3. Using Tab 8 (Patrimony & Household Ledger)
- All monetary columns in the workbook default to **blank** so no real family figures are ever guessed or exposed.
- Review once a year at the Co-Steward Retreat to audit your Patrimony Share (%) and confirm every planned support row has an explicit Mode (1, 2, or 3).

## 4. A Stated Purpose and a Prepared Steward for Each Entry (v7)
Holdings are held in trust for formation and service, not as a score of wealth. In the Patrimony & Household Ledger, columns **Stated Purpose (v7)** and **Prepared Steward (v7)** tie each entry to:
- **Stated purpose:** what this holding is for (for example, forming the next household, a productive enterprise, a place to gather, or local generosity).
- **Prepared steward:** the person being prepared to carry it, and how they are being trained before any handoff.

Favor what equips the next household to build and serve over passive wealth. The zero-strings gift rules in Section 2 are unchanged: purpose is decided up front, and once a clean gift is given it carries no strings. All money cells stay blank until filled privately.
""",
        encoding="utf-8",
    )

    prayer_cfg = data.get("prayer_ledger") or {}
    prayer_md = rituals_dir / "family_prayer_and_gratitude_ledger.md"
    p_intro = prayer_cfg.get(
        "intro",
        "A living family record of specific prayers, intercession, and answered prayers reviewed together once a year so children see God's faithfulness across decades.",
    )
    p_questions = prayer_cfg.get("annual_review_questions") or [
        "Which prayers from this year did God answer clearly—and how should we give thanks?",
        "Which long-horizon prayers are we still carrying into next year with steady faith?",
        "Where did our family worship, serve hands-on, and practice personal hospitality this year?",
    ]
    p_entries = prayer_cfg.get("entries") or [
        {"date": f"{chronicle_year}-01-01", "request": "Wisdom, health, and faithful character for our household and future allied families", "who": "Whole Family", "pillar": "Faith", "status": "Ongoing", "answer_note": ""},
    ]
    p_rows = ["| Date | Prayer Request / Need | Person / Household | Pillar / Scripture | Status | Answered / Provision Note |", "|---|---|---|---|---|---|"]
    for pe in p_entries:
        p_rows.append(
            f"| {pe.get('date', '')} | {pe.get('request', '')} | {pe.get('who', '')} | {pe.get('pillar', '')} | {pe.get('status', 'Ongoing')} | {pe.get('answer_note', '')} |"
        )
    prayer_md.write_text(
        f"""# {family_name} — Family Prayer & Answered-Prayer Ledger

*{p_intro}*

## Weekly & Annual Rhythm (Zero New Weeknight Slots)
- **Weekly:** Carry Sunday worship and community prayer requests home to the Sunday dinner table; keep entries brief and specific so children hear real prayers and later read real answers.
- **Annual (Charter Renewal):** Read back the past year's ledger, mark answered prayers, and note where the family worshiped, served, and gave.

## Active Prayer Ledger
{chr(10).join(p_rows)}

## Annual Review Prompts
"""
        + "\n".join(f"- {q}" for q in p_questions)
        + "\n",
        encoding="utf-8",
    )

    rc_data = data.get("reading_canon") or [
        {
            "tier": "Ages 0–6 (Read-Aloud Foundations)",
            "books": [
                {"title": "The Jesus Storybook Bible", "author": "Sally Lloyd-Jones", "pillar": "Faith", "why": "Shows how every biblical story points to Christ."},
                {"title": "Little House in the Big Woods", "author": "Laura Ingalls Wilder", "pillar": "Family", "why": "Models family thrift, gratitude, and joyful home culture."},
            ],
        },
        {
            "tier": "Ages 7–11 (Courage, Craft & Wonder)",
            "books": [
                {"title": "The Lion, the Witch and the Wardrobe", "author": "C. S. Lewis", "pillar": "Faith", "why": "Forms moral imagination around sacrifice and loyalty."},
                {"title": "Carry On, Mr. Bowditch", "author": "Jean Lee Latham", "pillar": "Intellectual", "why": "Self-taught discipline, navigation, and keeping your word."},
            ],
        },
        {
            "tier": "Ages 12–15 (Character, History & Citizenship)",
            "books": [
                {"title": "Little Women", "author": "Louisa May Alcott", "pillar": "Family", "why": "Sisterhood, duty, and discerning character in marriage."},
                {"title": "Johnny Tremain", "author": "Esther Forbes", "pillar": "Service", "why": "Humility, craft, and the cost of civic courage."},
            ],
        },
        {
            "tier": "Ages 16–18 (Conviction & Primary Sources)",
            "books": [
                {"title": "Mere Christianity", "author": "C. S. Lewis", "pillar": "Faith", "why": "Clear-eyed defense of historic Christian faith and virtue."},
                {"title": "The Federalist Papers (Selections)", "author": "Hamilton, Madison & Jay", "pillar": "Service", "why": "Primary-source constitutional reasoning over slogans."},
            ],
        },
        {
            "tier": "Ages 19–25 (Marriage, Stewardship & Legacy)",
            "books": [
                {"title": "The Meaning of Marriage", "author": "Timothy Keller (with Kathy Keller)", "pillar": "Faith", "why": "Covenant partnership and choosing a spouse with wisdom."},
                {"title": "Democracy in America (Selections)", "author": "Alexis de Tocqueville", "pillar": "Service", "why": "Why local associations, churches, and families sustain liberty."},
            ],
        },
    ]
    rc_lines = [f"# {family_name} — Age-Tiered Family Reading Canon", "", "*Read aloud when young, discuss at Sunday dinner as teens, and gift signed copies at milestone birthdays.*", ""]
    for tier_obj in rc_data:
        rc_lines.append(f"## {tier_obj.get('tier', 'Tier')}")
        for bk in tier_obj.get("books", []):
            rc_lines.append(f"- ***{bk.get('title', '')}*** by {bk.get('author', '')} *(Pillar: {bk.get('pillar', 'Intellectual')})* — {bk.get('why', '')}")
        rc_lines.append("")
    reading_md = rituals_dir / "reading_canon_by_age.md"
    reading_md.write_text("\n".join(rc_lines), encoding="utf-8")

    cs_cfg = data.get("co_steward_review") or {}
    cs_name = cs_cfg.get("co_steward_name") or (co_stewards[1] if len(co_stewards) > 1 else "Co-Steward")
    cs_md = rituals_dir / "co_steward_10min_review.md"
    cs_md.write_text(
        f"""# {family_name} — 10-Minute Co-Steward Voice Pass ({cs_name})

*A fast, low-friction review sheet so the Charter, seasonal traditions, and Mother-House rhythms carry both co-stewards' authentic voices.*

## 1. One-Page Charter Wording (3 Minutes)
- Does the motto (*"{data['motto']}"*) sound like us—or is there a warmer, truer phrase?
- Read the 5 pillars once: which single sentence feels stiff, wordy, or overly formal and should be softened into plain family speech?
- Is anything missing that you want our children to hear in *your* voice?

## 2. Seasonal & Hospitality Traditions (4 Minutes)
- **Advent, Christmas Eve & Easter:** Which 1–2 home traditions feel genuinely life-giving (keep), and which feel like performative clutter (cut)?
- **Hospitality & Open Table:** What makes hosting neighbors, community groups, and extended family feel joyful rather than exhausting?
- **Non-Competing Anchor Calendar:** Confirm which 1–2 annual anchors belong uniquely to the Mother-House so future married households never face holiday turf wars.

## 3. Mother-House Rhythms & Guardrails (3 Minutes)
- **Zero-Weeknight Rule:** Confirm that no new weeknight recurring obligations have crept in.
- **One Thing to Protect This Year:** Name the single family habit you most want protected over the next 12 months.
""",
        encoding="utf-8",
    )

    sl_cfg = data.get("sealed_letters") or {}
    sl_renewal = sl_cfg.get("renewal_date", f"First Sunday of January {chronicle_year + 1}")
    sl_md = letters_dir / f"sealed_letters_prompts_{chronicle_year}.md"
    sl_lines = [
        f"# {family_name} — {chronicle_year} Sealed Letters & Collapse Ledger Prompts",
        "",
        f"*Target Date: **{sl_renewal}** (Annual Charter Renewal). Write plainly—no polish required, no fabricated moments, just honest witness.*",
        "",
        "## 1. Spouse-to-Spouse Annual Sealed Letter",
        "- One concrete moment this year when I admired your character or steadiness.",
        "- One hard thing we carried together—and what it taught us about our marriage.",
        "- One blessing or prayer I am carrying for you into the coming year.",
        "",
        "## 2. Individual Sealed Letters to Each Child (Handed Over at Age 18 / 21)",
    ]
    if children:
        for ch in children:
            cname = ch.get("name", "Child")
            sl_lines.extend([
                f"### For {cname}",
                f"- **Who you were in {chronicle_year}:** Two specific traits, joys, or funny moments we never want to forget.",
                f"- **Where you grew:** One moment you showed courage, kindness, or grit this year.",
                f"- **Our blessing for your future:** One prayer for your faith, character, and future household.",
                "",
            ])
    else:
        sl_lines.extend([
            "- Two specific traits or moments from this year we never want to forget.",
            "- One way you grew in courage, kindness, or grit.",
            "- One blessing and prayer for your future.",
            "",
        ])
    sl_lines.extend([
        "## 3. Collapse Ledger Expansion Prompts (Honest Setbacks & Recovery)",
        "- **What broke or went harder than expected this year?** (Health, work, schedule, patience, or plans.)",
        "- **How did we repair, adapt, or hold the line?**",
        "- **What lesson do we want our children to inherit from this chapter so they never think strength means perfection?**",
    ])
    sl_md.write_text("\n".join(sl_lines) + "\n", encoding="utf-8")

    ci_md = letters_dir.parent / "courtship_interview_guide.md"
    ci_prompts = (data.get("marriage_guideposts") or {}).get("courtship_interview_prompts") or [
        "How did we actually meet, and what was each of our honest first impressions?",
        "What specific moment or character trait convinced each of us to say yes to marriage?",
        "What is our plainspoken advice to a future son-in-law or daughter-in-law joining our family?",
    ]
    ci_md.write_text(
        f"""# {family_name} — 15-Minute Courtship & Marriage Interview Guide

*Record on a phone voice memo (and optionally transcribe into plain text) so your children and grandchildren hear your real voices—not a polished essay.*

## Setup (2 Minutes)
- Quiet room, 15–20 minutes, no script. Say the date and both of your names at the start.
- Save the audio file alongside this guide in chronicle/{chronicle_year}/ as YYYY-MM-DD_courtship_interview.m4a (or .mp3) and a plain .txt transcript.

## Core Questions (12–15 Minutes)
"""
        + "\n".join(f"{i}. {q}" for i, q in enumerate(ci_prompts, start=1))
        + """
4. **Hard Seasons & Repair:** What was one genuinely difficult season early in our marriage, and what habit kept us united?
5. **What We Hope You Look For:** What 2–3 unglamorous, everyday traits matter most in a spouse over 40 years?

## Closing Blessing (1 Minute)
- End with a short spoken blessing for each child's future marriage and household.
""",
        encoding="utf-8",
    )

    # v8: short optional Die Well ritual module
    dw = get_die_well(data)
    die_well_md = rituals_dir / "die_well.md"
    dw_lines = [
        f"# {family_name} — Die Well (v8, Optional)",
        "",
        f"*{dw['intro']}*",
        "",
        "This short module helps the household prepare, while there is time, for a death that serves and teaches the next generation. It is optional, and each person fills in only what they wish to.",
        "",
    ]
    for idx_dw, (key, label, _prompt) in enumerate(V8_DIE_WELL_FIELDS, start=1):
        dw_lines.extend([f"## {idx_dw}. {label}", "", dw[key], ""])
    dw_lines.extend([
        "## When to Review",
        "",
        dw["review_rhythm"],
        "",
        "## Note",
        "",
        dw["note"],
        "",
        "The same items appear as Section C of the `Patrimony & Household Ledger` in the workbook.",
        "",
    ])
    dw_lines.extend(purpose_question_lines(data, "die_well"))
    die_well_md.write_text("\n".join(dw_lines), encoding="utf-8")

    # v9: optional "What Our History Gives the Next Generation" guide
    hl_md = rituals_dir / "what_our_history_gives_the_next_generation.md"
    hl_md.write_text(history_lessons_markdown(data), encoding="utf-8")
    hl_docx = rituals_dir / "what_our_history_gives_the_next_generation.docx"
    write_history_lessons_docx(data, hl_docx)

    # 5. Lineage folder
    shutil.copy2(core_outputs["workbook_xlsx"], lineage_dir / Path(core_outputs["workbook_xlsx"]).name)
    shutil.copy2(core_outputs["calendar_ics"], lineage_dir / Path(core_outputs["calendar_ics"]).name)
    (lineage_dir / "family_data.json").write_text(json.dumps(data, indent=2), encoding="utf-8")

    vg_path = lineage_dir / "verification_guardrails.md"
    vg_lines = [
        f"# {family_name} — Lineage Verification Guardrails",
        "",
        "## Hard Rules — What NOT to Overclaim",
    ]
    if guardrails:
        vg_lines.extend(f"- {g}" for g in guardrails)
    else:
        vg_lines.append("- Never teach an Unverified or single-source lead as Proven fact.")
        vg_lines.append("- Separate verified primary-source records from oral family lore.")
    vg_path.write_text("\n".join(vg_lines) + "\n", encoding="utf-8")

    return {
        "archive_dir": str(archive_dir),
        "readme_next_steward": str(readme_path),
        "steward_handoff_md": str(handoff_path),
        "family_practices_md": str(practice_path),
        "charter_md": str(charter_md_dest),
        "charter_docx": str(charter_docx_dest),
        "rites_playbook_md": str(rites_md),
        "alliance_house_md": str(alliance_md),
        "drift_and_collapse_md": str(drift_md),
        "do_you_know_20_md": str(dyk_md),
        "co_steward_retreat_md": str(retreat_md),
        "house_book_md": str(hb_md_path),
        "house_book_docx": str(hb_docx_path),
        "verification_guardrails_md": str(vg_path),
        "allied_houses_readme_md": str(allied_houses_readme_path) if allied_houses_readme_path else "",
        "allied_house_dirs": allied_house_dirs,
        "patrimony_guide_md": str(pat_md),
        "prayer_ledger_md": str(prayer_md),
        "reading_canon_md": str(reading_md),
        "co_steward_review_md": str(cs_md),
        "sealed_letters_prompts_md": str(sl_md),
        "courtship_interview_guide_md": str(ci_md),
        "die_well_md": str(die_well_md),
        "history_lessons_md": str(hl_md),
        "history_lessons_docx": str(hl_docx),
    }


def build_summary(
    data: Dict[str, Any],
    as_of: date,
    outputs: Dict[str, str],
    ics_events: int,
    summary_path: Path,
    base_dir: Optional[Path] = None,
) -> Dict[str, Any]:
    base_dir = (base_dir or summary_path.parent).resolve()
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
    holdings = (data.get("patrimony_ledger") or {}).get("holdings") or []
    support = (data.get("patrimony_ledger") or {}).get("formation_support_entries") or []
    ooa = get_order_of_authority(data)

    def _rel(pth: Any) -> Any:
        if not isinstance(pth, str) or not pth:
            return pth
        try:
            return Path(os.path.relpath(Path(pth).resolve(), base_dir)).as_posix()
        except ValueError:
            # Different drive (Windows): fall back to the file name.
            return Path(pth).name

    rel_outputs: Dict[str, Any] = {}
    for k, v in outputs.items():
        if isinstance(v, dict):
            rel_outputs[k] = {kk: ([_rel(x) for x in vv] if isinstance(vv, list) else _rel(vv)) for kk, vv in v.items()}
        elif isinstance(v, list):
            rel_outputs[k] = [_rel(x) for x in v]
        else:
            rel_outputs[k] = _rel(v)

    # v7: legacy first, lineage after it as the supporting check. Keys are unchanged.
    summary = {
        "family_name": data["family_name"],
        "as_of_date": as_of.isoformat(),
        "legacy_summary": {
            "highest_authority": ooa["highest_authority"],
            "order_when_priorities_conflict": ooa["order"],
            "pillars_defined": len(data["pillars"]),
            "pillar_names": [str(pl.get("pillar", "")) for pl in data["pillars"]],
            "co_stewards": len(data.get("co_stewards") or []),
            "children_tracked": len(data.get("children") or []),
            "legacy_model": str(data.get("legacy_model", "blended")),
            "allied_households": len(data.get("allied_households") or []),
            "patrimony_holdings": len(holdings),
            "formation_support_entries": len(support),
            "family_practices": family_practices.summary(data, as_of),
            "independent_decisions_reported": len(family_practices.independent_decisions(data, as_of)),
        },
        "culture_summary": {
            "pillars_defined": len(data["pillars"]),
            "ancestor_stories": len(data["stories"]),
            "calendar_events": len(data["calendar_events"]),
            "ics_events_exported": ics_events,
        },
        "v3_summary": {
            "co_stewards": len(data.get("co_stewards") or []),
            "children_tracked": len(data.get("children") or []),
            "rites_milestones": len(data.get("children") or []) * len(DEFAULT_RITE_MILESTONES),
            "non_negotiable_dates": len(data.get("non_negotiable_dates") or []),
            "collapse_ledger_entries": len(data.get("collapse_ledger") or []),
            "chronicle_entries": len(data.get("chronicle_entries") or []),
            "verification_guardrails": len(data.get("verification_guardrails") or []),
        },
        "v4_summary": {
            "legacy_model": str(data.get("legacy_model", "blended")),
            "has_marriage_formation_standards": bool(data.get("marriage_and_formation_standards")),
            "allied_households": len(data.get("allied_households") or []),
        },
        "cousin_network_summary": {
            "total_living_kin": total_kin,
            "outreach_status": outreach,
            "health_score": round(outreach["CURRENT"] / total_kin, 4) if total_kin else 1.0,
            "overdue_contacts": overdue_names,
        },
        "lineage_summary": {
            "total_entries": total_lin,
            "generations_covered": max_gen,
            "grades": grade_counts,
            "verification_rate": round((grade_counts["Proven"] + grade_counts["Probable"]) / total_lin, 4) if total_lin else 0.0,
        },
        "outputs": rel_outputs,
        "outputs_path_note": "Paths are relative to the folder containing this summary file.",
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
    parser.add_argument(
        "--export-archive",
        nargs="?",
        const="AUTO",
        default=None,
        help="Export complete 3-layer 100-year portable archive (optional target directory; defaults to <outdir>/<slug>_archive)",
    )
    parser.add_argument(
        "--chronicle-year",
        type=int,
        default=None,
        help="Target year for Annual House Book & Drift Audit (default: as-of year)",
    )
    args = parser.parse_args()

    if not args.gedcom and not args.family_json and not args.family_csv:
        parser.error("Provide at least one of --gedcom, --family-json, or --family-csv.")

    as_of = parse_iso_date(args.as_of) if args.as_of else date.today()
    if as_of is None:
        parser.error(f"Invalid --as-of date: {args.as_of}")

    for path in (args.gedcom, args.family_json, args.family_csv):
        if path is not None and not path.is_file():
            parser.error(f"Input file not found: {path}")
    try:
        data = merge_family_data(args.family_name, args.gedcom, args.family_json, args.family_csv)
    except (ValueError, OSError) as exc:
        parser.error(str(exc))

    args.outdir.mkdir(parents=True, exist_ok=True)
    slug = slugify(args.family_name)

    xlsx_path = args.outdir / f"{slug}_family_steward.xlsx"
    docx_path = args.outdir / f"{slug}_family_charter_and_stories.docx"
    md_path = args.outdir / f"{slug}_family_charter_and_stories.md"
    ics_path = args.outdir / f"{slug}_family_heritage.ics"
    summary_path = args.outdir / f"{slug}_summary.json"

    practice_path = args.outdir / f"{slug}_family_practices.md"
    practice_path.write_text(family_practices.worksheet(data, as_of, get_forward_plan(data)), encoding="utf-8")
    build_workbook(data, xlsx_path, as_of)
    build_charter_and_stories(data, docx_path, md_path, as_of)
    ics_count = build_ics_calendar(data, ics_path, as_of)

    outputs = {
        "family_practices_md": str(practice_path),
        "workbook_xlsx": str(xlsx_path),
        "charter_docx": str(docx_path),
        "charter_md": str(md_path),
        "calendar_ics": str(ics_path),
        "summary_json": str(summary_path),
    }
    chronicle_year = args.chronicle_year if args.chronicle_year is not None else as_of.year
    if args.export_archive is not None:
        archive_target = (
            args.outdir / f"{slug}_archive"
            if args.export_archive == "AUTO"
            else Path(args.export_archive)
        )
        archive_outputs = build_portable_archive(
            data=data,
            archive_dir=archive_target,
            slug=slug,
            as_of=as_of,
            chronicle_year=chronicle_year,
            core_outputs=outputs,
        )
        outputs["archive_dir"] = archive_outputs["archive_dir"]
        outputs["archive_files"] = archive_outputs
        # A copy of the archive must work after it leaves the original output folder.
        lineage_dir = archive_target / "lineage"
        archive_summary_path = lineage_dir / summary_path.name
        portable_outputs = {
            **outputs,
            "family_practices_md": archive_outputs["family_practices_md"],
            "charter_md": archive_outputs["charter_md"],
            "charter_docx": archive_outputs["charter_docx"],
            "workbook_xlsx": str(lineage_dir / xlsx_path.name),
            "calendar_ics": str(lineage_dir / ics_path.name),
            "summary_json": str(archive_summary_path),
        }
        build_summary(data, as_of, portable_outputs, ics_count, archive_summary_path)

    summary = build_summary(data, as_of, outputs, ics_count, summary_path)
    print(json.dumps(summary, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
