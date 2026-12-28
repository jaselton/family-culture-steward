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
DECISIONS = ("Keep", "Adapt", "Retire")
REVIEW_TITLE = "What we passed on"


def require_text(record: dict, key: str, path: str) -> None:
    if not isinstance(record.get(key), str) or not record[key].strip():
        raise ValueError(f"{path}.{key} needs a short description.")


def validate(data: dict, rite_ages: set[int]) -> None:
    """Check new fields before creating or overwriting any output files."""
    practices = data.get("family_practices", [])
    if not isinstance(practices, list):
        raise ValueError("family_practices must be a list.")
    for i, item in enumerate(practices):
        path = f"family_practices[{i}]"
        if not isinstance(item, dict):
            raise ValueError(f"{path} must be an object.")
        require_text(item, "practice", path)
        for key in FIELDS:
            if key in item and not isinstance(item[key], str):
                raise ValueError(f"{path}.{key} must be text.")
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
            if not isinstance(note.get("next_step", ""), str):
                raise ValueError(f"{at}.next_step must be text.")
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


def annual_notes(data: dict, as_of: date, year: int) -> list[tuple[str, str]]:
    """Use one source for the Word and Markdown House Books."""
    rows = []
    for item in data.get("family_practices", []):
        for note in reviews(item, as_of, year):
            text = note["observed"]
            if note.get("next_step"):
                text += "  Next time — " + note["next_step"]
            rows.append((f"{note['date']} · {note['decision']} · {item['practice']}", text))
    if not rows:
        rows.append(("Open question", "Who took the lead this year? What did they do in their own way?"))
    rows.append(("For the next household", "What should we keep, adapt or retire? What help would you welcome from us?"))
    return rows


def worksheet(data: dict[str, Any], as_of: date, forward_plan: dict) -> str:
    lines = [
        f"# {data['family_name']} — What we want to pass on",
        "",
        "At a meal or visit, tell one story. Let someone younger choose a part to try. "
        "Next time, let them lead while you help only where asked.",
        "",
        "Ask together, **what would we still want our grandchildren to do if they never saw this page?**",
        "",
    ]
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
        for note in reviews(item, as_of):
            lines.extend([f"**{note['date']} · {note['decision']}** — {note['observed']}", ""])
            if note.get("next_step"):
                lines.extend([f"Next time — {note['next_step']}", ""])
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

## A note to those who follow

Describe one time you lived this standard, including anything that went wrong. What do you hope someone younger will try in their own way?

| Date | What we tried | What we kept, changed or stopped | Who leads next |
| --- | --- | --- | --- |
| | | | |
"""
