# Family Culture & Heritage Steward (v16)

**Turn what your ancestry shows into a living legacy that helps the next generation.** A free, open-source Python engine and 5-skill AI bot package for building and actively stewarding a family's legacy: its standards (Faith, Family, Service, Intellectual, and Physical, which a family may rename or adjust), the rites that form the next generation, co-stewardship between spouses, an annual House Book, a patrimony plan, and a platform-independent **100-year portable archive**.

**Public bot template:** [Family Culture & Heritage Steward on Grok Bot](https://x.ai/bot/LTDM5Tl6XYOYa-Wa5clZm)

Ancestry is where this starts. What a family's history shows (the recurring standards, hard-won lessons, and examples of character) becomes guidance and practical help for children, grandchildren, and the households they form. Lineage vetting is the supporting step that makes those lessons trustworthy, so family lore is never passed on as fact. You can start from an ancestry bot's handoff, a GEDCOM export, family notes, or memory.

![Fictional Mercer Family Charter: what the family stood for, written down for the next generation, on one frameable page with the motto and five pillars](docs/images/img1_charter.png)

![Fictional Mercer Family 8-tab workbook: Family Standards & Traditions with weekly practices, annual traditions, and rites of passage](docs/images/img2_workbook.png)

![Fictional Mercer Family 100-year portable archive folder tree](docs/images/img3_archive.png)

*All previews show the fictional Mercer Family demo. No real family's records are in this repository.*

## What You Get

| Deliverable | Format | Contents |
| :--- | :--- | :--- |
| **Family Charter & Story Book** | `.docx` + `.md` | Frameable Page 1 Charter (with Co-Steward Anchor), marriage and formation standards, "On This Day" ancestor stories that turn history into dinner-table lessons, quarterly digest template, reunion checklist |
| **Family Steward Workbook** | `.xlsx` (8 tabs, live formulas) | `Family Dashboard`, `Family Standards & Traditions` (pillars, weekly practices, annual traditions), `Rites & Pace Tracker` (ages 7 to 30), `Patrimony & Household Ledger`, `Annual Family Calendar`, `Cousin & Kin Network`, `Lineage Evidence Ledger` (the supporting check: every ancestor graded Proven, Probable, Unverified, or Disproved), `Methodology & Privacy Guide` |
| **Annual House Book** | `.docx` + `.md` | The year's chronicle, non-negotiable dates, Collapse Ledger, Drift Audit, and verification guardrails, ready to print and bind |
| **3-Layer Portable Archive** | Directory bundle (`--export-archive`) | `README-FOR-THE-NEXT-STEWARD.md`, `charter/`, `rituals/` (rites of passage, co-steward retreat, prayer and gratitude ledger, reading canon by age, patrimony and stewardship guide, alliance-house and marriage formation), `houses/` (allied households), `chronicle/YYYY/house_book_YYYY.docx`, `lineage/` |
| **Family Heritage Calendar** | `.ics` (RFC 5545) | Annual recurring birthdays, ancestor anniversaries, and non-negotiable family dates |
| **Machine-Readable Summary** | `.json` | Verification rates, outreach health, overdue kin, and milestone counts |

It also supports families where the surname changes: daughter-line (`alliance_house`), patrilineal, and blended households, allied households of married children, and a patrimony planning ledger.

**Privacy in one line:** everything runs on your own computer, and the demo families (Mercer and Oakridge) are fictional.

**Using the bot?** Get the public Grok Bot template: [Family Culture & Heritage Steward](https://x.ai/bot/LTDM5Tl6XYOYa-Wa5clZm). The current skills are also in [`bot_package/`](bot_package/). You do not need the bot to use the engine.

## Quick Start (No Bot Required)

1. Clone and install:

```bash
git clone https://github.com/jaselton/family-culture-steward.git
cd family-culture-steward
pip install -r requirements.txt
```

2. Run the fictional **Mercer Family** demo (3-Layer Portable Archive + 2026 House Book). A GEDCOM is optional: the engine needs at least one of `--family-json`, `--gedcom`, or `--family-csv`. This demo uses the Mercer JSON for the family's standards, rites, and stories, and adds the GEDCOM for the fuller lineage and calendar:

```bash
python3 engine/family_culture_engine.py \
  --family-name "Mercer Family" \
  --gedcom tests/fixtures/mercer_family.ged \
  --family-json tests/fixtures/mercer_family.json \
  --outdir output/mercer_demo \
  --export-archive \
  --chronicle-year 2026
```

3. Check that it worked. `output/mercer_demo/` should contain:

```text
mercer_family_family_charter_and_stories.docx
mercer_family_family_charter_and_stories.md
mercer_family_family_steward.xlsx
mercer_family_family_heritage.ics
mercer_family_summary.json
mercer_family_archive/
  README-FOR-THE-NEXT-STEWARD.md
  charter/   rituals/   houses/   chronicle/2026/house_book_2026.docx   lineage/
```

The same files are pre-generated in [`examples/mercer_demo/`](examples/mercer_demo/), and the [v9 release](https://github.com/jaselton/family-culture-steward/releases/tag/v9) has them attached for download without Python.

**Start here to browse:** [`examples/mercer_demo/`](examples/mercer_demo/) holds the charter and story book, the 8-tab workbook, the calendar, and the full archive folder. Open `mercer_family_archive/README-FOR-THE-NEXT-STEWARD.md` first.

Same demo **without a GEDCOM** (JSON only). It produces the same set of files; the calendar is smaller because the GEDCOM's birthdays and anniversaries are not imported:

```bash
python3 engine/family_culture_engine.py \
  --family-name "Mercer Family" \
  --family-json tests/fixtures/mercer_family.json \
  --outdir output/mercer_no_gedcom \
  --export-archive \
  --chronicle-year 2026
```

Smaller **Oakridge** starter (JSON only, backward-compatible mode):

```bash
python3 engine/family_culture_engine.py \
  --family-name "Oakridge Family" \
  --family-json tests/fixtures/oakridge_starter.json \
  --outdir output/oakridge_demo
```

Then build your own family's legacy. Start from your family JSON (standards, traditions, children, co-stewards, stories), and add a GEDCOM if you have one:

```bash
python3 engine/family_culture_engine.py \
  --family-name "<Family Name>" \
  --family-json "<path/to/family.json>" \
  --gedcom "<path/to/tree.ged>" \
  --outdir output/my_family \
  --export-archive \
  --chronicle-year 2026
```

`--gedcom` is optional. Optional flags: `--family-csv` adds a living-kin list, `--as-of YYYY-MM-DD` fixes the reference date, and `--export-archive [DIR]` writes the 3-layer archive to `DIR` (or `<outdir>/<slug>_archive` if omitted).

## Repository Structure

```text
docs/images/                        # Preview images used at the top of this README
engine/
  family_culture_engine.py          # Clean-room v9 CLI engine (zero hardcoded family data)
bot_package/
  profile.md                        # Bot profile description
  heritage-getting-started.md       # Skill 1: First-run onboarding (ancestry handoff check + Co-Steward)
  heritage-charter-and-stories.md   # Skill 2: Charter, oscillating stories & Family Toast Standard
  heritage-lineage-vetter.md        # Skill 3: Supporting step: primary-source lineage vetting & grading
  heritage-cousin-network.md        # Skill 4: Cousin CRM, digest & reunion planner
  heritage-legacy-architecture.md   # Skill 5 (v10): 100-year archive, Rites, Drift Audit & House Book
tests/
  fixtures/                         # Fictional demo families only (Mercer & Oakridge)
  run_validation.py                 # 8-tab LibreOffice formula recalc + archive + .ics/.docx validator
examples/
  mercer_demo/                      # Pre-generated fictional Mercer Family v9 sample outputs
```

## Validation

```bash
python3 tests/run_validation.py
```

`run_validation.py` runs both fictional benchmarks, recalculates every 8-tab workbook in LibreOffice headless to verify **0 formula errors**, checks RFC 5545 `.ics` compliance, validates Charter and House Book `.docx` files, and verifies all 3 archive layers.

## Privacy

- This repository contains only the engine, the 5 skills, and **fictional** sample families. It contains no real family's records.
- Keep your own family files out of version control. `.gitignore` excludes private family folders (`private/`, `families/`), GEDCOM exports outside `tests/fixtures/`, generated `output/`, and local environments.
- Living relatives' phone numbers, street addresses, and personal emails stay private. Do not store SSNs, financial accounts, or private medical details in a family workbook.
- Before sharing a workbook outside the immediate family, remove the Cousin & Kin Network tab and redact living relatives' birth dates.

## GEDCOM Notes (Optional Input)

A GEDCOM is a useful supporting input, not a requirement. If you have one, it fills in lineage entries and calendar dates that the vetting step then checks, so the ancestor stories you pass on rest on real records.

- The engine reads GEDCOM 5.5 / 5.5.1 files (`.ged`), the format exported by Ancestry, FamilySearch, and MyHeritage. If your export is GEDCOM 7, export or convert to 5.5.1 first.
- People imported from a GEDCOM with a source citation start as **Probable**; people with no citation start as **Unverified**. Nothing imported is marked Proven until a primary record is checked. A `--family-json` file can carry your own grades, standards, stories, and co-stewards.

## Changelog

### v16 — Short Pillar Names and Larger Promo Images
- **Pillar names:** The five pillars are now named Faith, Family, Service, Intellectual, and Physical, without the parenthetical labels. Faith covers religion, Family covers kinship, and Service covers military and civic service. A family JSON that already names its own pillars keeps those names.
- **Archive README:** `README-FOR-THE-NEXT-STEWARD.md` now calls the history guide a standard guide, not an optional one.
- **Promo images:** The three preview images use larger text. The charter image now shows the family name, motto, and the five pillars with a short standard each.
- Existing family files keep working.

### v15 — Forward-Looking Ancestry and Two Purpose Questions
- **Forward-looking default:** `heritage-getting-started` now reads the ancestry, or what the family remembers, right after the handoff and brings back what it shows under the five pillars, with evidence grades, before proposing pillar standards and a forward-looking plan.
- **History guide:** `What Our History Gives the Next Generation` is a standard part of the build. The bot drafts lessons and practices grounded only in the record and presents them for the family to confirm or edit. Unconfirmed items stay marked as drafts or open prompts. The public engine now supports the optional life-stage lead table.
- **Forward plan:** optional `history_lessons.forward_plan` records, for each pillar, what the history shows, what the next generation should carry, and the next step at an existing rite or gathering, plus a short horizon. It is printed in the history guide, not on the one-page charter.
- **Purpose questions:** optional `purpose_questions` adds "What do you live for?" and "What would you die for?" as open prompts tied to the Order of Authority, the pillars, and Die Well. They appear in the Die Well module, the rites playbook, the Drift Audit, and the Annual House Book. Answers are never filled in for a real family.
- **Mercer demo:** the fictional demo now includes a life-stage lead table, drafted history lessons, a forward plan, and clearly fictional example answers to the two purpose questions.
- **Lineage vetting:** `heritage-lineage-vetter` ends by feeding vetted ancestors into the history guide.
- Existing family files keep working. No new recurring slot.

### v14 — Five Default Pillars
- **Default pillars:** When a family's JSON does not define `pillars`, the engine now uses five defaults, in this order: Faith (Religion), Family (Kinship), Service (Military and Civic), Intellectual, and Physical. Families may rename or adjust them. A family JSON that already names its own pillars keeps those names.
- **Service (Military and Civic)** covers serving others, civic duty, and military service where a family has it. Military service is not required of every family.
- **Mercer demo:** The fictional Mercer Family pillars and pillar references are remapped to the five defaults, in that order. Its mission line now names faith, family kinship, service, lifelong learning, and physical endurance.
- **Skills:** `heritage-legacy-architecture` adds Section 15, Five Default Pillars. `heritage-getting-started` and `heritage-charter-and-stories` now give the five defaults as the recommended examples.
- **Template source:** version labels updated to v14. The Engine Setup and Updates section and the template link are kept.

### v13 — Both Sides of the Family (Optional)
- **Skill content only:** `heritage-legacy-architecture` adds an optional principle to Section 6, Alliance-House & Multi-Surname Legacy: before a family gives its blessing to a marriage, it can ask one more question, whether the grandchildren will be proud of both sides of their family. The prospective spouse's own faith and character remain first. It is a consideration alongside the family's existing marriage standards, not a veto based on pedigree. Standing is earned by character, not pedigree, so the family looks at the faith and conduct of the prospective spouse's family. A person who has risen above a hard upbringing can still meet this, and the family should not be too rigid.
- The engine is unchanged, so generated outputs are unchanged. No new workbook tab and no new recurring slot.
- **Template source:** version labels updated to v13 in the template README, the demo wording in `heritage-getting-started`, and the `heritage-legacy-architecture` description. The Engine Setup and Updates section and the template link are kept.

### v12 — Life-Stage Lessons, Work and Service, Succession, and Ancestor Longevity (Optional)
- **Skill content only:** `heritage-legacy-architecture` adds optional guidance for any family:
  - Life-stage lessons, each with one character lesson and one action, leading the history guide while keeping every existing entry.
  - A short charter renewal of about 10 minutes for young children, with long lists of open questions moved to a later-in-the-year follow-up.
  - A work ladder merged into the existing Age 7, 12, 16, and 18 rites, and service habits distinct from paid work.
  - Durable assets as a safety net that does not excuse heirs from working.
  - Die Well succession for several households: a custodian and a successor named by the parents, not by birth order; a complete copy for each household; each household controls its own branch; joint decisions at an existing annual council; and prompts on guardianship with counsel and care of an aging parent.
  - Limits on reclaiming a hometown or alma mater: the default is to stay engaged, with four legitimate reasons to stop or leave, what comfort looks like, and loyalty from a distance.
- **New Section 14:** optional ancestor longevity and family health history as possible early warning signs for the next generation, with cautions that it is not medical advice and that lifespan alone does not diagnose anything, and with privacy for living relatives.
- The engine is unchanged, so generated outputs are unchanged. No new workbook tab and no new recurring slot.
- **Template source:** version labels updated to v12 in the template README, the demo wording in `heritage-getting-started`, and the `heritage-legacy-architecture` description. The Engine Setup and Updates section and the template link are kept.

### v11 — Don't Abandon Your Hometown or Your Alma Mater (Optional)
- **Skill content only:** `heritage-legacy-architecture` gains Section 13, an optional principle for any family: don't abandon your hometown or your alma mater, because they become part of your legacy whether you like it or not, and sometimes the hard option is to go back and reclaim them when they have gone astray. Reclaiming is described as civic and institutional engagement.
- The section shows how the bot can help a family name those places and schools, say what each one gave them, decide how to stay engaged, face the hard option, and hand the principle on to children and the households they form.
- The engine is unchanged, so generated outputs are unchanged. No new workbook tab and no new recurring slot.
- **Template source:** version labels updated to v11 in the template README, the demo wording in `heritage-getting-started`, and the `heritage-legacy-architecture` description. The Engine Setup and Updates section and the template link are kept.

### v10 — Optional Multi-Generational Stewardship Ideas
- **Skill content only:** `heritage-legacy-architecture` gains Section 12, five optional suggestions for families thinking beyond their own children to grandchildren and later generations, paraphrased from public posts by Johann Kurtz, author of *Leaving a Legacy*, with links to the posts: grandparents have a duty to posterity; a family home ready for grandchildren; planning for grandchildren, not only children; lasting families work, and their children work; and, if an inheritance is ever unequal, being clear why and saying so.
- The unequal-inheritance point is kept as an open question, and inheritance decisions are noted as belonging with qualified legal and tax counsel.
- The engine is unchanged, so generated outputs are unchanged. No new workbook tab and no new recurring slot.
- **Template source:** version labels updated to v10 in the template README, the demo wording in `heritage-getting-started`, and the `heritage-legacy-architecture` description.

### v9 — What Our History Gives the Next Generation (Optional)
- **History-to-legacy guide:** `--export-archive` writes `rituals/what_our_history_gives_the_next_generation.md` and a phone-readable `.docx` copy. Ancestry is the source; the guide leads with the help it gives children, grandchildren, and the households they form.
- **Each entry** pairs a verified ancestor story or recorded hard season with what the record shows, its source, its evidence grade, the lesson for the next generation, a practice to carry on, the life stage where it helps, and a question or resource. A **By Life Stage** index groups the entries, and a short guardrail says to tell each lesson with its grade.
- **Optional and backward compatible:** new optional family JSON field `history_lessons` (`title`, `intro`, `how_to_use`, `life_stages`, `entries`). Without it, the guide is built from the existing stories and Collapse Ledger, carrying over verified facts, citations, grades, dinner-table prompts, and recorded lessons, and leaving unwritten lessons, practices, and life stages as open prompts. Existing outputs are otherwise unchanged. No new workbook tab and no new recurring slot.
- **Bot package:** `heritage-cousin-network` now lists the workbook tabs in the legacy-first order, and `heritage-getting-started` includes the **Engine Setup and Updates** section.
- **Validation:** `run_validation.py` adds v9 checks for the guide, its `.docx` copy, and the archive README.

### v8 — Die Well (Optional)
- **Die Well:** A modest, optional addition. Death is certain, and how a person dies can be a last act of service and an example for those who come after. Living well now leads into dying well, and the wish to die well leads back to living well. Each family fills it in under its own faith or highest standard.
- **New archive module:** `rituals/die_well.md` covers living well now in light of death, spiritual preparation, reconciling relationships, preparing heirs and the handoff to the next steward, wishes for a funeral or memorial that tells what the person stood for, and where end-of-life documents are kept (location only). It is private household planning, not legal, medical, or estate-planning advice.
- **Workbook:** The same items appear as **Section C: Die Well** at the bottom of the existing `Patrimony & Household Ledger` tab. No new tab; the legacy-first tab order is unchanged.
- **Charter:** A brief one-paragraph **Die Well** mention after the marriage standards, below the pillars. The five pillars and the Order of Authority are unchanged.
- **Optional and backward compatible:** New optional family JSON field `die_well` (`intro`, `living_well_now`, `spiritual_preparation`, `reconciling_relationships`, `preparing_heirs_and_handoff`, `funeral_or_memorial_wishes`, `end_of_life_documents_location`, `review_rhythm`, `note`, `charter_line`). Existing family files run unchanged, and missing items show open prompts. The annual review uses an existing gathering, so no new recurring slot is added.
- **Validation:** `run_validation.py` adds v8 checks for the Die Well module, workbook section, and charter mention.

### v7 — Order of Authority, Restraint & Duty, and Legacy-First Outputs
- **Order of Authority above the pillars:** The Family Charter now opens its standards with an Order of Authority: the highest authority the family answers to, and the order used when priorities conflict. The public default is an open prompt for the family to name its highest authority. The Annual Drift Audit adds one question: *Where this year did comfort, status, or capability overrule the family's highest standard?*
- **Restraint & Duty:** Each rite of passage carries a restraint-and-duty element (new `Restraint & Duty (v7)` column in `Rites & Pace Tracker`, plus a section in `rites_of_passage_playbook.md`). The marriage standards gain a restraint-and-duty order. Each patrimony and formation-support entry can carry a stated purpose and a prepared steward (new columns on `Patrimony & Household Ledger`). The zero-strings gift rules are unchanged, and money cells stay blank.
- **Beyond the Household:** The Annual House Book ends with a short section for the church, civic body, or service commitment the household belongs to and the other families it serves alongside, marked **local and private**.
- **Optional and backward compatible:** New family JSON fields `order_of_authority`, `rite_restraint_and_duty`, `marriage_restraint_and_duty`, `beyond_the_household`, `drift_audit.highest_standard_overruled`, and per-entry `purpose` / `prepared_steward`. Existing family files run unchanged.
- **Legacy ahead of ancestry:** Workbook tabs are now ordered `Family Dashboard`, `Family Standards & Traditions`, `Rites & Pace Tracker`, `Patrimony & Household Ledger`, `Annual Family Calendar`, `Cousin & Kin Network`, `Lineage Evidence Ledger`, `Methodology & Privacy Guide`. The Dashboard opens with the legacy sections and places `LINEAGE & EVIDENCE HEALTH` below them as the supporting check. `summary.json` lists `legacy_summary` before `lineage_summary` (keys unchanged) and records output paths relative to its own folder instead of absolute local paths. The charter file names are unchanged; the document heading now reads as a living legacy charter.
- **Archive README:** Fixed the stale "7-tab" label (the workbook has 8 tabs) and listed the v6 living-household modules and the v7 additions.

### v6 — Patrimony, Stewardship & Living Household OS
- **Tab 8: `Patrimony & Household Ledger` (Planning Tool Only — Not Legal or Tax Advice):** Live-formula Patrimony vs. Liquid-Cash Audit (all dollar figures intentionally blank by default) + the **3-Mode Zero-Strings Reconciliation Protocol** (*Clean Gift*, *Arm's-Length Deal*, *Shared Mother-House Patrimony*).
- **Six New Portable Archive Modules:** `rituals/patrimony_and_stewardship_guide.md`, `rituals/family_prayer_and_gratitude_ledger.md`, `rituals/reading_canon_by_age.md`, `rituals/co_steward_10min_review.md`, `chronicle/<year>/letters/sealed_letters_prompts_<year>.md`, and `chronicle/<year>/courtship_interview_guide.md`.
- **Fact-Checked Historical Case Studies:** Tightened Roman *gens*, Japanese *mukoyōshi* (Suzuki's Osamu Suzuki, Toyota's Risaburo Toyoda), Maria Theresa (Habsburg-Lorraine) vs. earlier Spanish Habsburgs (Charles II, d. 1700), and Washington/Adams examples.

### v4–v5 — Mission-Command & Federated Alliance-House OS
- **Daughter-Line, Patrilineal & Blended Legacy Models (`legacy_model`):** First-class support for `"alliance_house"` (all-daughter / multi-surname households), `"patrilineal"`, and `"blended"` family architectures—recognizing that durable 100-year families outgrow any single surname.
- **Alliance-House & Marriage Formation Playbook (`rituals/alliance_house_and_marriage_formation.md`):** Automatically exported inside `--export-archive` with four concrete operating pillars: forming children to marry well (Ages 4–25), the In-Law Alliance Covenant (honoring the new head of house without overreach or smothering), stewarding new family formations (patrimony over entitlement), and uniting multi-surname cousins around one Mother-House table.
- **Upgraded Ages 16–25 Rites & Pace Milestones:** Weaves plainspoken spouse-vetting standards, household readiness, pre-marriage alliance preparation, and allied-household launch checkpoints into `Rites & Pace Tracker` (8-tab `.xlsx`, 0 LibreOffice formula errors) and `rites_of_passage_playbook.md`.
- **Allied Households Registry & Charter Covenant:** Track future and current married children's family formations (`allied_households`) and embed your `marriage_and_formation_standards` directly into the Charter & Story Book.

### v3 — Durable Multi-Generational Legacy OS
- **3-Layer 100-Year Portable Archive (`--export-archive`):** Generates `README-FOR-THE-NEXT-STEWARD.md`, `charter/`, `rituals/`, `chronicle/YYYY/`, and `lineage/` in open, human-readable formats built for the 3-2-1 backup standard.
- **Annual House Book (`--chronicle-year YYYY`):** Compiles the year's Chronicle highlights, non-negotiable dates, Collapse Ledger, Annual Drift Audit, and verification guardrails into a print-ready `house_book_YYYY.docx` and `.md`.
- **7th Live-Formula Excel Tab (`Rites & Pace Tracker`):** Dynamically tracks children's age-tiered rites and Age-Indexed Pace Checks (Ages 7, 12, 16, 18, 21, 25, 30) with zero formula errors in LibreOffice Calc.
- **Native Co-Steward Mode:** Equal partner authorship (`co_stewards`), Covenant Anchor on Page 1 of the Charter, and a 70/30 Annual Co-Steward Retreat playbook.
- **5th Bundled Skill (`heritage-legacy-architecture`):** Guides families through Co-Steward Mode, Rites of Passage & Pace Checks, the Annual 3rd-Gen Drift Audit, the Collapse Ledger, and the Emory "Do You Know?" 20-Question Audit.

## License

MIT. See [LICENSE](LICENSE).
