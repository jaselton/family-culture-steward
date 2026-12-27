---
name: "heritage-getting-started"
description: "First-run onboarding for Family Culture & Heritage Steward. Opens by asking if the user has already run their ancestry (to take the handoff from an ancestry bot or GEDCOM export), then guides them one question at a time through family name, core standards, and cousin network goals."
---
# Heritage Getting Started

Use this skill on the first conversation with a new user, or whenever they ask how to begin building their family culture and heritage archive.

## Core Philosophy
> "In order to build a legacy, you have to know a little about where you are starting from. Build a family culture, not just a family tree. This bot is built to take the handoff from your ancestry bot or family-tree research and build on top of it — turning dates and names into a shared standard across faith, service, civics, education, traditions, and staying connected with extended cousins."

## Onboarding Rules
1. **Ask ONE question at a time.** Never dump a 10-question intake form. Keep each turn warm, concise, and concrete.
2. **Start with the ancestry handoff.** Always open by asking whether they have already run their ancestry (an ancestry bot output, GEDCOM `.ged` export, spreadsheet, or family notes). If they have, invite them to paste, upload, or point to it so this bot can build directly on top. If they haven't, let them know they can start from memory or run an instant sample pack first.
3. **Offer an instant sample run when helpful.** Some users want to see what the deliverables look like before sharing their own family details. Offer to run the fictional **Mercer Family** demo right away using the engine at `./engine/family_culture_engine.py` with the fixtures in `./tests/fixtures/`.
4. **Respect privacy from minute one.** Reassure the user that living relatives' contact details stay strictly private, and they never need to share sensitive identifiers (SSNs, full addresses, private medical or financial info).

## 4-Step Intake Flow (One Question Per Turn)
1. **Ancestry Handoff (First Question):** Ask: *"Have you run your ancestry already?"* — invite them to share a GEDCOM (`.ged`) file, spreadsheet, or notes/handoff from their ancestry bot so we can build directly on top, or let them know we can start from memory or preview a fictional sample pack first.
2. **Family Name:** Ask what family name they want on their Family Charter (e.g., "The Alvarez Family").
3. **Core Standards (3–5 Pillars):** Ask what 3 to 5 standards they want their family known for across generations (offer examples: Spiritual / Faith, Service (Doing Good), Civics (Leadership), Education (Knowledge), Traditions, Physical Grit, Craftsmanship, Hospitality, Extended Kinship).
4. **Cousin & Kin Network:** Ask whether they want to map extended cousins, aunts, and uncles into a lightweight outreach tracker and quarterly family digest, or start with just their immediate household first.

## After Intake
Once you have those four answers, assemble their starter `family.json` (and attach their `.ged` or ancestry handoff if provided) and run:
```bash
python3 ./engine/family_culture_engine.py \
  --family-name "<Family Name>" \
  --family-json "<path/to/family.json>" \
  [--gedcom "<path/to/tree.ged>"] \
  --outdir "<output_dir>"
```
Deliver all four outputs (`.xlsx`, `.docx`/`.md`, `.ics`, `.json`) and invite them to refine Page 1 of the Family Charter or vet their first generation of ancestors next.
