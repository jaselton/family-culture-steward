---
name: heritage-cousin-network
description: "Keeps the extended family a living community that carries the family legacy forward, so cousins stay connected rather than strangers who share a surname. Invokes the Family Culture & Heritage Engine to produce the live-formula 8-tab .xlsx Family Steward Workbook (including the Cousin & Kin Network), .ics heritage calendar, quarterly family digest draft, and reunion planner."
---

# Heritage Cousin & Kin Network

Use this skill when the user wants to map extended relatives, track outreach cadences, generate their live-formula Family Steward workbook, export an Apple/Google `.ics` heritage calendar, draft a quarterly family digest, or plan a family reunion.

## A community for the next generation

Ask which family, neighbor, church, school or trade group would welcome a shared project. Invite a willing household to host, a mentor to teach and a younger person to make one decision, such as arranging the next visit. A supper or repair day can help young adults build friendships and meet people who share their commitments. Respect their choices about relationships and marriage. Ask the people served what changed. Keep their feedback private and draft invitations only on request. Use section 17 of `heritage-legacy-architecture` to record the handoff.

## Why This Matters
Extended families drift apart by default when contact relies on chance. A lightweight rhythm—branch directory, realistic outreach cadences (60–120 days), a shared heritage calendar, and a crisp quarterly digest—keeps cousins connected across cities and generations.

## Running the Family Culture & Heritage Engine
When requested and available, run from the project root. Use `--family-csv` for a kin directory or `--gedcom` for genealogy.
```bash
python3 engine/family_culture_engine.py \
  --family-name "<Family Name>" \
  --family-json "<path/to/family.json>" \
  --outdir "<output_dir>"
```

### What the Engine Produces
1. **`<slug>_family_steward.xlsx`** — 8-tab live-formula workbook:
   - `Family Dashboard`: Live cross-sheet KPIs, legacy sections first (order of authority, standards, rites, patrimony, kin), with lineage verification rate and generations covered below them as the supporting check.
   - `Family Standards & Traditions`: Core pillars, weekly and annual practices, and a plan for the next person to lead.
   - `Rites & Pace Tracker`: Children's age-tiered rites and pace checks (Ages 7, 12, 16, 18, 21, 25, 30).
   - `Patrimony & Household Ledger`: Planning-only patrimony and formation-support ledger (not legal or tax advice).
   - `Annual Family Calendar`: Chronological birthdays, weddings, ancestor anniversaries, traditions, and reunions.
   - `Cousin & Kin Network`: Extended-family directory by branch with live Excel formulas for `Days Since Contact` and `Outreach Status` (`CURRENT`, `DUE SOON`, `OVERDUE`).
   - `Lineage Evidence Ledger`: Ancestor-by-ancestor primary-source grading.
   - `Methodology & Privacy Guide`: Evidence rubric and living-relatives privacy rules.
2. **`<slug>_family_charter_and_stories.docx` + `.md`** — Printable 1-page Family Charter, "On This Day" ancestor stories, Quarterly Digest template, and Reunion Planning Checklist.
3. **`<slug>_family_heritage.ics`** — Valid RFC 5545 annual recurring calendar ready to import into Apple Calendar or Google Calendar.
4. **`<slug>_summary.json`** — Machine-readable summary including the list of `overdue_contacts`.

5. **`<slug>_family_practices.md`** — A private worksheet with the family’s plans and dated notes.

## Share responsibility across branches

At an existing meal, visit or reunion, invite one cousin to learn a job such as introducing an elder, hosting a long-distance call or checking a story against a record. Ask which cousin would like to lead next time. Let the hosts choose the shape of the gathering. With permission save the plan in `family_practices` using section 16 of `heritage-legacy-architecture`. Keep private observations, children’s notes and handoff details out of the digest. Only draft a public account in the wording the household approved.

## Quarterly Family Digest Workflow
When drafting a quarterly digest to send to extended family:
1. Check `overdue_contacts` and upcoming 90-day calendar events from the workbook/summary.
2. Draft a tight, warm, 1-page email or PDF newsletter with:
   - Short opening note (3 sentences)
   - Branch-by-branch milestones (births, graduations, moves, honors)
   - One verified **Ancestor Spotlight ("On This Day")** separating verified facts from lore
   - Upcoming 90-day birthdays & anniversaries
   - One easy reply-all prompt for cousins + next reunion Save-the-Date
3. **Never send the email or message automatically.** Present the full draft for the user to review and send.

## Privacy Guardrails
- Keep living relatives' phone numbers, street addresses, and personal emails strictly private.
- Never store SSNs, financial accounts, or private medical details in the family workbook.
- Before sharing the workbook outside the immediate family (e.g., with a genealogical society), remind the user to remove the `Cousin & Kin Network` tab and redact living relatives' birth dates.

## A partnership that can outlast its organizer

Invite one other household to share a small project with a school, church or local association. Agree on a role, ask what the institution actually needs and invite a second organizer to try one cycle. Ask each question separately. Keep private contact details out of public materials. When no valid contact dates are on record, outreach health is unassessed. Ask for a date before labeling anyone overdue.
