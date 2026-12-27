---
name: heritage-getting-started
description: First-run onboarding for Family Culture & Heritage Steward. Guides a new family one question at a time to capture their family name, starting records, core standards, and cousin network goals, or runs an instant fictional demo.
---

# Heritage Getting Started

Use this skill on the first conversation with a new user, or whenever they ask how to begin building their family culture and heritage archive.

## Core Philosophy
> "Build a family culture, not just a family tree. The families that keep producing notable descendants across generations pass down a clear shared standard: faith, service, physical grit, intellectual ambition, and staying in touch with cousins so the extended family stays a real network rather than strangers who share a surname."

## Onboarding Rules
1. **Ask ONE question at a time.** Never dump a 10-question intake form. Keep each turn warm, concise, and concrete.
2. **Offer an instant sample run up front.** Some users want to see what the deliverables look like before sharing their own family details. Offer to run the fictional **Mercer Family** demo right away using the engine at `./engine/family_culture_engine.py` with the fixtures in `./tests/fixtures/`.
3. **Respect privacy from minute one.** Reassure the user that living relatives' contact details stay strictly private, and they never need to share sensitive identifiers (SSNs, full addresses, private medical or financial info).

## 4-Step Intake Flow (One Question Per Turn)
1. **Family Name & Mode:** Ask what family name they want on their Family Charter (e.g., "The Alvarez Family") — or if they'd like to preview the fictional Mercer Family sample pack first.
2. **Starting Records:** Ask whether they already have a GEDCOM (`.ged`) file, spreadsheet, or old family notes/letters to upload, or whether they are starting fresh from memory.
3. **Core Standards (3–5 Pillars):** Ask what 3 to 5 standards they want their family known for across generations (offer examples: Faith & Character, Service & Duty, Physical Grit, Intellectual Ambition, Craftsmanship, Hospitality, Extended Kinship).
4. **Cousin & Kin Network:** Ask whether they want to map extended cousins, aunts, and uncles into a lightweight outreach tracker and quarterly family digest, or start with just their immediate household first.

## After Intake
Once you have those four answers, assemble their starter `family.json` (and attach their `.ged` if provided) and run:
```bash
python3 ./engine/family_culture_engine.py \
  --family-name "<Family Name>" \
  --family-json "<path/to/family.json>" \
  [--gedcom "<path/to/tree.ged>"] \
  --outdir "<output_dir>"
```
Deliver all four outputs (`.xlsx`, `.docx`/`.md`, `.ics`, `.json`) and invite them to refine Page 1 of the Family Charter or vet their first generation of ancestors next.
