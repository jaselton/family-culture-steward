# Family Culture & Heritage Steward (v3)

**Durable Multi-Generational Legacy Operating System** — a clean-room Python engine and 5-skill AI bot package that turns verified family genealogy (GEDCOM or JSON/CSV) into a living family culture and platform-independent **100-year portable archive**.

Built to take the handoff from an ancestry bot or family-tree research and build on top of it: moving from static dates on a pedigree chart to shared standards, honest oscillating narratives, age-tiered rites of passage, extended-cousin outreach, and an annual bound House Book.

## What's New in v3
- **3-Layer 100-Year Portable Archive (`--export-archive`):** Generates `README-FOR-THE-NEXT-STEWARD.md`, `charter/`, `rituals/`, `chronicle/YYYY/`, and `lineage/` in open, human-readable formats built for the 3-2-1 backup standard.
- **Annual House Book (`--chronicle-year YYYY`):** Compiles the year's Chronicle highlights, non-negotiable dates, Collapse Ledger, Annual Drift Audit, and verification guardrails into a print-ready `house_book_YYYY.docx` and `.md`.
- **7th Live-Formula Excel Tab (`Rites & Pace Tracker`):** Dynamically tracks children's age-tiered rites and Age-Indexed Pace Checks (Ages 7, 12, 16, 18, 21, 25, 30) with zero formula errors in LibreOffice Calc.
- **Native Co-Steward Mode:** Equal partner authorship (`co_stewards`), Covenant Anchor on Page 1 of the Charter, and a 70/30 Annual Co-Steward Retreat playbook.
- **5th Bundled Skill (`heritage-legacy-architecture`):** Guides families through Co-Steward Mode, Rites of Passage & Pace Checks, the Annual 3rd-Gen Drift Audit, the Collapse Ledger, and the Emory "Do You Know?" 20-Question Audit.

## Core Deliverables

| Deliverable | Format | Contents |
| :--- | :--- | :--- |
| **Family Steward Workbook** | `.xlsx` (7 tabs, live formulas) | `Family Dashboard`, `Lineage Evidence Ledger`, `Cousin & Kin Network`, `Annual Family Calendar`, `Family Standards & Traditions`, `Rites & Pace Tracker`, `Methodology & Privacy Guide` |
| **Family Charter & Story Book** | `.docx` + `.md` | Frameable Page 1 Charter (with Co-Steward Anchor), "On This Day" ancestor stories, quarterly digest template, reunion checklist |
| **Family Heritage Calendar** | `.ics` (RFC 5545) | Annual recurring birthdays, ancestor anniversaries, and non-negotiable family dates |
| **3-Layer Portable Archive** | Directory bundle (`--export-archive`) | `README-FOR-THE-NEXT-STEWARD.md`, `charter/`, `rituals/`, `chronicle/YYYY/house_book_YYYY.docx`, `lineage/` |
| **Machine-Readable Summary** | `.json` | Verification rates, outreach health, overdue kin, and v3 milestone counts |

## Repository Structure

```text
engine/
  family_culture_engine.py          # Clean-room v3 CLI engine (zero hardcoded family data)
bot_package/
  profile.md                        # Bot profile description
  heritage-getting-started.md       # Skill 1: Ancestry handoff + Co-Steward onboarding
  heritage-charter-and-stories.md   # Skill 2: Charter, oscillating stories & Family Toast Standard
  heritage-lineage-vetter.md        # Skill 3: Primary-source genealogy vetting & grading
  heritage-cousin-network.md        # Skill 4: Cousin CRM, digest & reunion planner
  heritage-legacy-architecture.md   # Skill 5 (v3): 100-year archive, Rites, Drift Audit & House Book
tests/
  fixtures/                         # Fictional demo families only (Mercer & Oakridge)
  run_validation.py                 # 7-tab LibreOffice formula recalc + archive + .ics/.docx validator
  privacy_scan.py                   # Recursive clean-room privacy scanner (including .xlsx/.docx XML)
examples/
  mercer_demo/                      # Pre-generated fictional Mercer Family v3 sample outputs
```

## Quick Start

Install Python dependencies:

```bash
pip install -r requirements.txt
```

Run the full fictional **Mercer Family** v3 demo (GEDCOM + JSON + 3-Layer Portable Archive + 2026 House Book):

```bash
python3 engine/family_culture_engine.py \
  --family-name "Mercer Family" \
  --gedcom tests/fixtures/mercer_family.ged \
  --family-json tests/fixtures/mercer_family.json \
  --outdir output/mercer_demo \
  --export-archive \
  --chronicle-year 2026
```

Run the smaller **Oakridge** starter (JSON only, backward-compatible mode):

```bash
python3 engine/family_culture_engine.py \
  --family-name "Oakridge Family" \
  --family-json tests/fixtures/oakridge_starter.json \
  --outdir output/oakridge_demo
```

Build on your own ancestry handoff:

```bash
python3 engine/family_culture_engine.py \
  --family-name "<Family Name>" \
  --family-json "<path/to/family.json>" \
  --gedcom "<path/to/tree.ged>" \
  --outdir output/my_family \
  --export-archive \
  --chronicle-year 2026
```

Optional flags: `--family-csv` adds a living-kin list, `--as-of YYYY-MM-DD` fixes the reference date, and `--export-archive [DIR]` writes the 3-layer archive to `DIR` (or `<outdir>/<slug>_archive` if omitted).

## Validation & Privacy Audit

```bash
python3 tests/run_validation.py
```

`run_validation.py` runs both fictional benchmarks, recalculates every 7-tab workbook in LibreOffice headless to verify **0 formula errors**, checks RFC 5545 `.ics` compliance, validates Charter and House Book `.docx` files, and verifies all 3 archive layers.

## Privacy

- This repository contains only the engine, the 5 skills, and **fictional** sample families. It contains no real family's records.
- Keep your own family files out of version control. `.gitignore` excludes private family folders (`private/`, `families/`), GEDCOM exports outside `tests/fixtures/`, generated `output/`, and local environments.
- Living relatives' phone numbers, street addresses, and personal emails stay private. Do not store SSNs, financial accounts, or private medical details in a family workbook.
- Before sharing a workbook outside the immediate family, remove the Cousin & Kin Network tab and redact living relatives' birth dates.

## License

MIT. See [LICENSE](LICENSE).
