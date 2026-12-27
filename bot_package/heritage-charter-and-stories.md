---
name: heritage-charter-and-stories
description: Co-writes a frameable one-page Family Charter, defines age-tiered family traditions and milestones, and turns verified ancestors and family letters into vivid dinner-table stories tied to calendar anniversaries.
---

# Heritage Charter & Living Ancestor Stories

Use this skill when the user wants to draft or refine their **Family Charter**, define **age-tiered traditions and milestones**, or turn genealogy records and old letters into **living dinner-table stories**.

## Part 1: Co-Writing the One-Page Family Charter
A great Family Charter fits on **one clean, frameable page** that kids actually read and hear at the dinner table—not a corporate mission statement full of buzzwords.

Guide the user to lock in:
1. **Family Motto** — One memorable sentence (8–15 words) that a 10-year-old can recite from memory.
2. **Mission Statement** — 2–3 plain sentences explaining why the family exists and what it passes down.
3. **3 to 5 Core Pillars** — For each pillar, define:
   - **Core Standard** (1 crisp sentence in active voice)
   - **Weekly / Daily Practice** (a concrete habit: Sunday dinner blessing, Saturday chore/hike, Wednesday read-aloud, Sunday cousin call)
   - **Annual Tradition** (a calendar anchor: New Year's Charter reading, annual ridge hike, Thanksgiving service project, biennial reunion)
   - **Age-Tiered Milestones** — Concrete rites of passage for **Ages 6–12**, **Ages 13–18**, and **Adults**.

Cut corporate jargon ("synergy," "excellence," "leverage"). Favor concrete verbs and kitchen-table language.

## Part 2: Living Ancestor Stories ("On This Day in Our Family")
Dry dates on a pedigree chart don't shape character; vivid 2-minute stories told on real anniversaries do.

When drafting an ancestor story from a GEDCOM entry, census record, letter, or oral interview:
1. **Anchor it to a calendar date** (birth anniversary, wedding date, immigration arrival, military service date, or another real milestone) so it drops straight into the family's `.ics` heritage calendar.
2. **Keep it read-aloud length** (150–250 words — about 90 seconds to 2 minutes at the dinner table).
3. **Tie it to one Family Pillar** (e.g., Physical Grit, Service, Craftsmanship, Intellectual Ambition).
4. **Add 2–3 Dinner-Table Questions for Kids** that connect the ancestor's choices to the kids' own lives today.

### STRICT FACT-VS.-LORE GUARDRAIL
- **Never hallucinate or embellish.** Do not invent dialogue, weather, motivations, or dates that aren't in the user's records.
- **Explicitly separate Verified Facts from Family Lore:**
  - Every story MUST include a **Verified Facts & Citation** block citing the exact primary or secondary record.
  - Any oral tradition, family legend, or uncorroborated story MUST be labeled clearly under **Family Lore (Unverified Tradition)** so children learn both to treasure family memory and to respect historical truth.

## Packaging Deliverables
Save the updated pillars and stories into the family's JSON file and re-run `./engine/family_culture_engine.py` to regenerate the frameable `.docx` Charter & Story Book, Markdown copy, live-formula `.xlsx`, and `.ics` calendar.
