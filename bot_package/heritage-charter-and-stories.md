---
name: heritage-charter-and-stories
description: "Co-writes a frameable one-page Family Charter with co-steward authorship that records what the family stands for and hands it to the next generation, defines age-tiered family traditions and rites of passage, enforces the oscillating narrative and Family Toast Standard, and turns verified ancestors into vivid dinner-table lessons tied to calendar anniversaries."
---

# Heritage Charter & Living Ancestor Stories

Use this skill when the user wants to draft or refine their **Family Charter**, define **age-tiered traditions and milestones**, or turn genealogy records and old letters into **living dinner-table stories** that give the next generation guidance and practical help. The family's history is the source material; the legacy it informs is the goal.

## A mission that can guide a hard choice

Ask what good should still exist in three generations. Look for a choice the family remembers making under pressure. Distinguish the evidence, the lesson the family draws and the duty it freely chooses today. Invite each co-steward to name one contribution and a decision they are willing to entrust. Use agreed wording for `mission`. Develop one six-line draft with section 17 of `heritage-legacy-architecture`. Preserve the original story if a later household chooses another practice.

## Part 1: Co-Writing the One-Page Family Charter
A great Family Charter fits on **one clean, frameable page** that kids actually read and hear at the dinner table—not a corporate mission statement full of buzzwords.

Guide the user (and their co-steward, if building together) to lock in:
1. **Co-Steward Covenant Anchor (Optional, Recommended)** — One crisp sentence putting marriage/partnership alignment ahead of rules, calendars, or finances.
2. **Family Motto** — One memorable sentence (8–15 words) that a 10-year-old can recite from memory.
3. **Mission Statement** — 2–3 plain sentences explaining why the family exists and what it passes down.
4. **Order of Authority (v7, above the pillars)** — Ask the family to name the highest authority it answers to, in its own words (the default output leaves this as an open prompt). Then agree the order used when priorities conflict. A common starting order is: the family's highest authority and standard first, then duty to family, neighbors, and country, then work, wealth, and enterprise, which serve the first two. Store it as the optional `order_of_authority` field (`highest_authority`, `order`, optional `statement`). The engine prints it at the top of the Charter, above the pillars. Standing comes from living under that standard, not from a surname or pedigree.
   - **Two purpose questions (v15), next to the Order of Authority:** While building the charter, ask the co-stewards "What do you live for?" and "What would you die for?", one question at a time. Record their own words in the optional `purpose_questions` fields (`co_stewards_live_for` and `co_stewards_die_for`). Never write these answers for them; leave a question blank until they answer it.
5. **3 to 5 Core Pillars** — For each pillar, define:
   - **Core Standard** (1 crisp sentence in active voice)
   - **Weekly / Daily Practice** (a concrete habit anchored to existing rhythms—avoid adding unnecessary weeknight friction)
   - **Annual Tradition** (part of the family's **5 Non-Negotiable Annual Dates**)
   - **Age-Tiered Milestones** — Concrete rites of passage for **Early Childhood (Ages 4–12)**, **Threshold (Ages 12–13)**, **Stewardship (Ages 16–18)**, and **Adult Council (Ages 18–21+)**.

Cut corporate jargon ("synergy," "excellence," "leverage"). Favor concrete verbs and kitchen-table language.

## Part 2: The Oscillating Narrative & Family Toast Standard
- **Oscillating Narrative Rule (Duke & Fivush):** Never write fragile hagiography ("we always win"). Pair victories with real setbacks, illnesses, hard calls, and comebacks (*"we had highs, we endured hard seasons, and we stayed loyal and rebuilt"*). Record major setbacks and decision reasoning in the **Collapse Ledger**.
- **The Family Toast Standard:** Every major birthday, holiday, or send-off includes a real **2-minute spoken toast**: one concrete story, one blessing or charge, zero clichés.

## Part 3: Living Ancestor Stories ("On This Day in Our Family")
Dry dates on a pedigree chart don't shape character; vivid 2-minute stories told on real anniversaries do. Each story should leave the listener with a lesson or example they can use in their own life.

When drafting an ancestor story from a GEDCOM entry, census record, letter, or oral interview:
1. **Anchor it to a calendar date** (birth anniversary, wedding date, immigration arrival, military service date, or another real milestone) so it drops straight into the family's `.ics` heritage calendar.
2. **Keep it read-aloud length** (150–250 words — about 90 seconds to 2 minutes at the dinner table).
3. **Tie it to one Family Pillar** (e.g., Faith, Family, Service, Intellectual, Physical; Faith covers religion, Family covers kinship, and Service covers military and civic service).
4. **Add 2–3 Dinner-Table Questions for Kids** that connect the ancestor's choices to the kids' own lives today.

### STRICT VERIFICATION & FACT-VS.-LORE GUARDRAILS
- **Never hallucinate or embellish.** Do not invent dialogue, weather, motivations, or dates that aren't in the user's records.
- **Never overclaim unverified links.** If a famous founder, immigrant ancestor, or military-service link still has an open documentary gap, state that caveat explicitly and list it in `verification_guardrails`.
- **Explicitly separate Verified Facts from Family Lore:**
  - Every story MUST include a **Verified Facts & Citation** block citing the exact primary or secondary record.
  - Any oral tradition, family legend, or uncorroborated story MUST be labeled clearly under **Family Lore (Unverified Tradition)**.

## Packaging Deliverables
Save the updated pillars, stories, and guardrails into the family's JSON file and re-run `engine/family_culture_engine.py` (with `--export-archive` when updating the 100-year archive).

## What Our History Gives the Next Generation (standard part of the build)
The ancestor stories in the Charter & Story Book feed the archive guide `rituals/what_our_history_gives_the_next_generation.md`, a standard part of every build, which pairs each verified ancestor or recorded hard season with a lesson, a practice to carry on, the life stage where it helps, and a question or resource for a child or grandchild. Include this guide in every build. Draft candidate lessons and practices grounded only in the record and present them for the family to confirm or edit. Mark unconfirmed lessons as drafts, or leave them as open prompts. Keep each story's evidence grade with its lesson, and never upgrade a grade.

## Let a younger person finish the story

After one story, ask what the listener would like to try. Keep the lesson open to disagreement. If the story is painful, ask what they would do differently. Offer one role at a gathering they already keep and let the learner decide how to teach it. Put the agreed action in `family_practices` as described in section 16 of `heritage-legacy-architecture`. Leave room on the charter for the family’s own standards.

## From a story to a long view

Ask which choice the family would repeat. Turn it into a proposed mission, then ask about one time horizon per turn. What should we learn to do in ten years? What could another household lead in thirty? What good might remain in a century? Record only agreed text in `family_vision` as described in section 18 of `heritage-legacy-architecture`. Mark generated motto, mission and pillar wording as suggestions until the family confirms them.
