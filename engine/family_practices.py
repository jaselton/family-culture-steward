"""Plans are invitations. Only a family's dated notes describe what happened."""
from __future__ import annotations

from datetime import date
from pathlib import Path
from typing import Any, Optional

FIELDS = {
    "pillar": "Which family standard does this serve?",
    "origin": "What memory, source or new need led us here? Label family lore.",
    "standard": "What do we want a grandchild to understand?",
    "practice": "What small job can we do together?",
    "occasion": "Which meal, visit or gathering already gives us the chance?",
    "mentor": "Who can show how it works?",
    "learner": "Who wants to try it?",
    "teach_back": "What could the learner lead, then teach someone else?",
    "household": "What could a new household keep, blend with another tradition or change?",
    "review_at": "When will we ask the learner what worked?",
}
# Optional companion fields. Use the existing plan and dated reviews as the
# single source of truth across the planner, the workbook and both House Books.
LEGACY_FIELDS = {
    "practice_id": "Practice ID",
    "duty": "Responsibility to carry forward",
    "serves": "People or institution served",
    "resource": "What we will build or care for",
    "stewards": "Who looks after each part",
    "entrusted_decision": "Decision offered to the learner",
    "limits": "Limits and when to ask for help",
    "sign_of_help": "How we hope to tell it helped",
    "holding_id": "Holding ID",
    "rite_age": "Related milestone age",
}
VISION_FIELDS = {
    "year_10": "In 10 years",
    "year_30": "In 30 years",
    "year_100": "In 100 years",
    "enterprise": "Work and enterprise",
    "formation": "Preparing a household",
    "institution": "A lasting local partnership",
    "absence_plan": "A year without the usual leader",
    "first_step": "First action and review date",
}
REVIEW_FIELDS = {
    "inherited": "What guided us",
    "built": "What we built",
    "independent_decision": "Decided without prompting",
    "benefit": "What changed for those served",
    "still_with_mentor": "Still with the older steward",
    "absence_result": "What continued or stalled without the usual leader",
    "duty_next": "What continues in another form",
    "next_step": "Next time",
}
ANNUAL_QUESTIONS = (
    ("What have we inherited?", "Which story or conviction guided a choice? What is the source?"),
    ("What have we built?", "Which skill, enterprise or resource grew through our work? Who maintains it?"),
    ("Who benefits?", "What did the people we serve ask for? What did they say helped?"),
    ("Who is being formed?", "Who can now do the work and teach someone else?"),
    ("What have we entrusted?", "What did a learner decide independently? What did each steward let go of?"),
    ("What survives our absence?", "If the usual leader were away for a year, what could continue? Test one small part and record what stalled."),
)
DECISIONS = ("Keep", "Adapt", "Retire")
REVIEW_TITLE = "What we passed on"


def require_text(record: dict, key: str, path: str) -> None:
    if not isinstance(record.get(key), str) or not record[key].strip():
        raise ValueError(f"{path}.{key} needs a short description.")


def validate(data: dict, rite_ages: set[int]) -> None:
    """Check new fields before creating or overwriting any output files."""
    vision = data.get("family_vision", {})
    if not isinstance(vision, dict):
        raise ValueError("family_vision must be an object.")
    for key in VISION_FIELDS:
        if key in vision and not isinstance(vision[key], str):
            raise ValueError(f"family_vision.{key} must be text.")
    practices = data.get("family_practices", [])
    if not isinstance(practices, list):
        raise ValueError("family_practices must be a list.")
    seen = set()
    for i, item in enumerate(practices):
        path = f"family_practices[{i}]"
        if not isinstance(item, dict):
            raise ValueError(f"{path} must be an object.")
        require_text(item, "practice", path)
        for key in (*FIELDS, *LEGACY_FIELDS):
            if key in item and not isinstance(item[key], str):
                raise ValueError(f"{path}.{key} must be text.")
        ref = item.get("practice_id", "").strip()
        if ref:
            if ref in seen:
                raise ValueError(f"{path}.practice_id needs a unique label.")
            seen.add(ref)
        if item.get("rite_age") and item["rite_age"] not in {str(n) for n in rite_ages}:
            raise ValueError(f"{path}.rite_age must be a supported milestone age.")
        if item.get("holding_id"):
            ledger = data.get("patrimony_ledger")
            holdings = ledger.get("holdings") if isinstance(ledger, dict) else None
            if (not item["holding_id"].strip() or not isinstance(holdings, list)
                    or not all(isinstance(h, dict) for h in holdings)
                    or sum(h.get("id") == item["holding_id"] for h in holdings) != 1):
                raise ValueError(f"{path}.holding_id must match exactly one holding in patrimony_ledger.holdings.")
        reviews = item.get("reviews", [])
        if not isinstance(reviews, list):
            raise ValueError(f"{path}.reviews must be a list.")
        for j, note in enumerate(reviews):
            at = f"{path}.reviews[{j}]"
            if not isinstance(note, dict):
                raise ValueError(f"{at} must be an object.")
            try:
                day = date.fromisoformat(note.get("date"))
                if day.isoformat() != note["date"]:
                    raise ValueError
            except (ValueError, TypeError):
                raise ValueError(f"{at}.date needs a real date in YYYY-MM-DD form.") from None
            require_text(note, "observed", at)
            if note.get("decision") not in DECISIONS:
                raise ValueError(f"{at}.decision must be Keep, Adapt or Retire.")
            for key in REVIEW_FIELDS:
                if not isinstance(note.get(key, ""), str):
                    raise ValueError(f"{at}.{key} must be text.")
    for i, child in enumerate(data.get("children", [])):
        path = f"children[{i}].completed_rites"
        notes = child.get("completed_rites", {})
        if not isinstance(notes, dict):
            raise ValueError(f"{path} must map milestone ages to completion notes.")
        for age in notes:
            if age not in {str(n) for n in rite_ages}:
                raise ValueError(f"{path} has an unknown milestone age {age}.")
            require_text(notes, age, path)


def reviews(item: dict, as_of: date, year: Optional[int] = None) -> list[dict]:
    """Keep input order for same-day notes and exclude later observations."""
    return sorted(
        (n for n in item.get("reviews", []) if n["date"] <= as_of.isoformat()
         and (year is None or int(n["date"][:4]) == year)),
        key=lambda n: n["date"],
    )


def summary(data: dict, as_of: date) -> dict[str, int]:
    counts = {"unreviewed": 0, "keep": 0, "adapt": 0, "retire": 0}
    for item in data.get("family_practices", []):
        notes = reviews(item, as_of)
        counts[notes[-1]["decision"].lower() if notes else "unreviewed"] += 1
    return counts


def note_details(note: dict) -> list[str]:
    return [f"{label} — {note[key]}" for key, label in REVIEW_FIELDS.items()
            if note.get(key, "").strip()]


def linked_name(item: dict) -> str:
    return " · ".join(filter(None, (item.get("practice_id"), item["practice"])))


def independent_decisions(data: dict, as_of: date) -> list[tuple[dict, dict]]:
    """Only explicit reports count. A later ordinary review cannot erase one."""
    return sorted(
        ((item, note) for item in data.get("family_practices", [])
         for note in reviews(item, as_of) if note.get("independent_decision", "").strip()),
        key=lambda pair: pair[1]["date"],
    )


def dashboard(data: dict, as_of: date) -> list[tuple[str, str]]:
    decisions = independent_decisions(data, as_of)
    if decisions:
        item, note = decisions[-1]
        latest = reviews(item, as_of)[-1]
        return [
            ("Last independent decision", f"{note['date']} · {linked_name(item)} — {note['independent_decision']}"),
            ("Effect reported that day", note.get("benefit") or "Ask the person served."),
            ("Still with the mentor that day", note.get("still_with_mentor") or "Ask what still needed help."),
            ("Next step for this practice", f"{latest['decision']} · " + (
                latest.get("next_step") or latest.get("duty_next") or
                ("Does the duty continue?" if latest["decision"] == "Retire" else "Which decision can they try next?"))),
        ]
    for item in data.get("family_practices", []):
        notes = reviews(item, as_of)
        if item.get("entrusted_decision") and (not notes or notes[-1]["decision"] != "Retire"):
            return [("Last independent decision", "None recorded"),
                    ("Proposed decision", f"{linked_name(item)} — {item['entrusted_decision']}")]
    return [("Last independent decision", "None recorded"),
            ("For the next gathering", "Which decision could a willing learner take on?")]


def service_links(data: dict, as_of: date, year: int) -> list[str]:
    """Link only practices reviewed in this volume to the people they serve."""
    return [f"{linked_name(item)} — {item['serves']}" for item in data.get("family_practices", [])
            if item.get("serves") and reviews(item, as_of, year)]


def vision_rows(data: dict) -> list[tuple[str, str]]:
    """Only family-authored plans. A century is a hope, never an assigned obligation."""
    vision = data.get("family_vision", {})
    return [(label, vision[key].strip()) for key, label in VISION_FIELDS.items()
            if vision.get(key, "").strip()]


def annual_notes(data: dict, as_of: date, year: int) -> list[tuple[str, str]]:
    """Use one source for the Word and Markdown House Books."""
    rows = []
    for item in data.get("family_practices", []):
        for note in reviews(item, as_of, year):
            parts = [note["observed"], *note_details(note)]
            if note["decision"] == "Retire" and not note.get("duty_next"):
                parts.append("Does the duty continue in another form?")
            rows.append((f"{note['date']} · {note['decision']} · {linked_name(item)}", "  ".join(parts)))
    rows.sort(key=lambda row: row[0][:10])  # ISO dates, stable for same-day entries
    if not rows:
        rows.append(("Open question", "Who took the lead this year? What did they do in their own way?"))
    rows.append(("For the next household", "What should we keep, adapt or retire? What help would you welcome from us?"))
    rows.extend(ANNUAL_QUESTIONS)
    return rows


def worksheet(data: dict[str, Any], as_of: date, forward_plan: dict) -> str:
    lines = [
        f"# {data['family_name']} — What we want to pass on",
        "",
        "At a meal or visit, tell one story. Let someone younger choose a part to try. "
        "Next time, let them lead while you help only where asked.",
        "",
        "**What good should still exist in three generations because our family took responsibility for it?**",
        "",
    ]
    vision = vision_rows(data)
    if vision:
        lines.extend(["## Where we hope to go", "", "These are hopes each household can revisit.", ""])
        lines.extend(f"- **{label}** · {value}" for label, value in vision)
        lines.append("")
    if forward_plan["has_horizon"]:
        lines.extend([forward_plan["horizon"], ""])
    plans = data.get("family_practices", [])
    if not plans:
        lines.extend(["## Choose one practice", ""])
        for row in forward_plan["rows"]:
            if row["has_step"]:
                lines.extend([f"One idea from the forward plan for **{row['pillar']}** — {row['next_step']}", ""])
                break
        lines.extend(f"- {question}" for question in FIELDS.values())
        lines.append("")
    for i, item in enumerate(plans, 1):
        def field(key: str) -> str:
            return item.get(key, "").strip() or f"_{FIELDS[key]}_"

        lines.extend([
            f"## {i}. {field('practice')}", "",
            f"- **Pillar** · {field('pillar')}",
            f"- **Where it comes from** · {field('origin')}",
            f"- **What matters** · {field('standard')}",
            f"- **When we will try it** · {field('occasion')}",
            f"- **Who will show us** · {field('mentor')}",
            f"- **Who wants a turn** · {field('learner')}",
            f"- **Let them lead** · {field('teach_back')}",
            f"- **In a home of their own** · {field('household')}",
            f"- **Ask again** · {field('review_at')}", "",
        ])
        if any(item.get(key) for key in LEGACY_FIELDS):
            lines.extend(["### The responsibility behind the practice", ""])
            lines.extend(f"- **{label}** · {item[key]}" for key, label in LEGACY_FIELDS.items() if item.get(key))
            lines.append("")
        for note in reviews(item, as_of):
            lines.extend([f"**{note['date']} · {note['decision']}** — {note['observed']}", ""])
            for detail in note_details(note):
                lines.extend([detail, ""])
    lines.extend([
        "## When someone starts a household", "",
        "Ask each person what they loved growing up and what they would do differently. "
        "Choose one custom from each side or invent one together. Decide what help you want from older relatives, "
        "and which decisions belong to your home.", "",
        "## At the next gathering", "",
        "Ask the learner, “What would you show someone younger? What would you change?” "
        "Record the date, one thing that happened, a choice to **keep, adapt or retire** the practice, "
        "and who will take the next turn. A lesson learned from stopping counts too.", "",
        "Before handing over the archive, let the next steward find the story, explain what is known "
        "and what is remembered, and add their own account to a copy. Ask what they want to share.", "",
    ])
    return "\n".join(lines)


def write_once(path: Path, content: str) -> None:
    """The family owns these pages after the first export."""
    try:
        with path.open("x", encoding="utf-8") as f:
            f.write(content)
    except FileExistsError:
        if not path.is_file():
            raise


HANDOFF = """# Who will carry this forward?

Write here together. This page stays in the archive when you export again. Keep passwords, keys, and contact details elsewhere.

## Agree on the work

- Who has agreed to look after the archive this year?
- Who will learn alongside them and take over if needed?
- Which households want a copy? What may we share with each one?
- What remains private to one person or household?

## Try the handoff at a gathering you already keep

Give the next steward an approved backup. Let them try the following without directions from the current keeper.

1. Open the charter and a past House Book from the backup on another device.
2. Find a story and the record behind it. Tell a younger relative which parts are documented and which are memories.
3. Find a practice in [the family worksheet](rituals/family_practices.md). Ask who has led it lately and what they changed.
4. Add a dated note to a working copy and show another person how to find it. Leave the original and sealed years alone.

## A year without the usual leader

Imagine the regular keeper is unavailable for a year. Which work stops first? Ask a willing backup to try one part without reminders. Agree on what needs permission. Record the observed result, what failed and a date to try again. Keep imagined outcomes separate from this log.

## Handoff log

Add a line each time. Leave an unfinished step open until someone has tried it.

| Date | Who tried | What they opened or taught | What was missing | Who will fix it and when |
| --- | --- | --- | --- | --- |
| | | | | |
"""

HOUSEHOLD = """# What we choose for our home

This page belongs to the people forming this household. Keep private answers in your own copy. Put only what you agree to share in a shared archive. The engine leaves this page alone on later exports.

## Around our table

- Each of us brings a story or custom from home. What did it teach us? What would we rather leave behind?
- When our customs differ, what standard do we share? How could we make room for both sides?
- Which new tradition will we start together? Give it a place in a meal or visit we already keep.
- Who will lead the first time? What small responsibility could a child or cousin grow into?
- What help would we welcome from the older generation? What decisions will we make ourselves?

## Our work and our neighbors

- Which responsibility from either side still matters here? How can it change if we move or the family business closes?
- Which decisions belong to each of us in earning, caring, teaching, faith and hospitality?
- Whom could we invite to a meal or a project so young people can build friendships, meet mentors and learn a useful trade?

## What we want to build together

- In ten years, what skill, trade, business or other productive resource would we like to have built together?
- Which habit will help us prepare for marriage or a household of our own? Who models that well?
- Which church, school or local organization could we strengthen through years of useful work?
- What would we choose to pass on in thirty years? What good might remain in a century, even if the form changes?

## A note to those who follow

Describe one time you lived this standard, including anything that went wrong. What do you hope someone younger will try in their own way?

| Date | What we tried | What we kept, changed or stopped | Who leads next |
| --- | --- | --- | --- |
| | | | |
"""
