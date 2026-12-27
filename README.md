# Family Culture & Heritage Steward

Clean-room engine, skills, and sample fixtures for the **[Family Culture & Heritage Steward](https://x.ai/bot/BJ8l1pap-qcqpNEOcbr6J)** Grok Bot.

Most family trees end up in a drawer once the novelty of "who were my great-grandparents?" wears off. This project takes genealogy one step further: it turns verified family history into a living family culture.

> "In order to build a legacy, you have to know a little about where you are starting from."

## Start with the ancestry handoff

The bot is designed to pick up where ancestry research leaves off. On a first conversation it opens with one question:

> **"Have you run your ancestry already?"**

- **If yes**, share the handoff from your ancestry bot, a GEDCOM (`.ged`) export, a spreadsheet, or family notes, and the steward builds directly on top of it.
- **If no**, start from memory, or preview the fictional Mercer Family sample pack first.

After the handoff, onboarding asks one question at a time: the family name for the charter, 3 to 5 core standards, and whether to map the extended cousin network or start with the immediate household.

## What it produces

The engine writes four deliverables for a family:

| Deliverable | File | Contents |
| --- | --- | --- |
| Family Steward Workbook | `.xlsx` | 6 tabs with live Excel formulas: Family Dashboard, Lineage Evidence Ledger, Cousin & Kin Network, Annual Family Calendar, Family Standards & Traditions, Methodology & Privacy Guide. |
| Family Charter & Ancestor Story Book | `.docx` and `.md` | A frameable one-page Family Charter, "On This Day" ancestor stories that separate verified facts from family lore, a quarterly cousin digest template, and a reunion checklist. |
| Heritage Calendar | `.ics` | Annual recurring birthdays, ancestor anniversaries, and family traditions, ready to import into Apple Calendar or Google Calendar. |
| Structured Summary | `.json` | A machine-readable snapshot of lineage grades, verification rates, kin-network health, and overdue check-ins. |

Lineage links are graded **Proven**, **Probable**, **Unverified**, or **Disproved**. The skills never invent ancestors, dates, or citations.

## Repository layout

```
engine/family_culture_engine.py   Clean-room generator (Python 3, openpyxl, python-docx)
bot_package/                      Bot profile and the four heritage skills
  profile.md
  heritage-getting-started.md
  heritage-charter-and-stories.md
  heritage-lineage-vetter.md
  heritage-cousin-network.md
tests/fixtures/                   Fictional Mercer Family and Oakridge starter fixtures
tests/run_validation.py           Validation suite for both fictional benchmarks
examples/                         Pre-generated Mercer Family demo outputs
```

## Quick start

```bash
python3 -m pip install openpyxl python-docx
```

Run the fictional **Mercer Family** demo (a four-generation GEDCOM plus family JSON):

```bash
python3 engine/family_culture_engine.py \
  --family-name "Mercer Family" \
  --gedcom tests/fixtures/mercer_family.ged \
  --family-json tests/fixtures/mercer_family.json \
  --outdir output/mercer_demo
```

Run the smaller **Oakridge** starter (family JSON only, no GEDCOM):

```bash
python3 engine/family_culture_engine.py \
  --family-name "Oakridge Family" \
  --family-json tests/fixtures/oakridge_starter.json \
  --outdir output/oakridge_demo
```

Build on your own ancestry handoff the same way, pointing `--gedcom` at your export and `--family-json` at your family file:

```bash
python3 engine/family_culture_engine.py \
  --family-name "<Family Name>" \
  --family-json "<path/to/family.json>" \
  --gedcom "<path/to/tree.ged>" \
  --outdir output/my_family
```

Optional: `--family-csv` adds a living-kin list, and `--as-of YYYY-MM-DD` fixes the reference date used for outreach status.

## Tests

```bash
python3 tests/run_validation.py
```

The suite runs both fictional benchmarks, recalculates every workbook in LibreOffice headless, checks for zero formula errors, and validates the `.ics` and `.docx` structure. LibreOffice, `openpyxl`, and `python-docx` are required.

## Privacy

- This repository contains only the engine, the skills, and **fictional** sample families. It contains no real family's records.
- Keep your own family files out of version control. `.gitignore` excludes private family folders (`private/`, `families/`), GEDCOM exports outside `tests/fixtures/`, generated `output/`, and local environments.
- Living relatives' phone numbers, street addresses, and personal emails stay private. Do not store SSNs, financial accounts, or private medical details in a family workbook.
- Before sharing a workbook outside the immediate family, remove the Cousin & Kin Network tab and redact living relatives' birth dates.
- The bot drafts digest emails and archive requests for review. It never sends them on its own.

## License

MIT. See [LICENSE](LICENSE).
