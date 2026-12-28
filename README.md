# Family Culture & Heritage Steward

**What do you hope your grandchildren will still do when you’re no longer there to remind them?**

Start with one family story, a lesson from a hard year, or a tradition you wish you’d had. Choose something to do together, give someone younger a real part, then let them lead. When they form a household of their own, they decide what to keep, change or begin.

## Try it at your next family meal

1. **[Get the offline planner](start.html)**. On GitHub, choose **Download raw file** and open the saved `start.html` in your browser. No installation, account or family tree is needed.
2. Choose **See an example** to meet the fictional Mercers, or start with your own memory. Pick a small job and someone who wants to learn it.
3. **Print this page** makes a keepsake for the selected practice. **Save plan** downloads all your practices in one JSON file. Keep that file private. The planner has no autosave.
4. After you try it, choose **Open a plan** and add a dated note under **Review**. Ask the learner what they would keep, adapt or retire. Save the updated copy.

[See a finished plan](examples/mercer_demo/mercer_family_family_practices.md) · [Read the Annual House Book](examples/mercer_demo/mercer_family_archive/chronicle/2026/house_book_2026.md) · [Use the Grok Bot template](https://x.ai/bot/LTDM5Tl6XYOYa-Wa5clZm) · [Run the Python engine](#build-the-full-archive)

[![The offline family planner showing Clara teaching Owen to plant a kitchen garden, with a printable keepsake beside it](docs/images/planner.png)](start.html)

## How a tradition changes hands

The fictional Mercers remember Arthur opening his workshop during a freeze to help his neighbors. Records establish his trade. The early morning rescue is family lore.

Years later, Clara brings bean seeds to a neighbor who wants basil for soup. **Ask first** becomes the lesson. Next spring, Clara will ask the neighbor what to plant and show Owen how to sow a row. In an apartment, the same habit might mean growing herbs on a windowsill to share.

| At this stage | Give someone a real responsibility |
| --- | --- |
| Childhood | Help an adult welcome a guest, then introduce someone at the next supper. |
| Adolescence | Lead a service project, ask what is needed and teach one skill to a cousin. |
| Forming a household | [Choose what to carry from both families](examples/mercer_demo/mercer_family_archive/houses/clara_mercer_s_future_family_formation/OUR-HOME.md), start one custom together and name the help you would welcome. |
| Stewardship | [Try the handoff](examples/mercer_demo/mercer_family_archive/STEWARD-HANDOFF.md). Have someone else open a backup, find a story, check its source and add a note to a working copy. |

## What the full archive gives you

The free Python engine works locally. Start with the planner’s JSON, family notes in structured JSON, a GEDCOM export or a CSV of living kin. The [five bot skills](bot_package/) are optional.

- **[Charter and Story Book](examples/mercer_demo/mercer_family_family_charter_and_stories.md)** in Word and Markdown. Set your order of authority and shared standards. The default pillars are Faith, Family, Service, Intellectual and Physical. Families can rename or replace them.
- **[Family Steward Workbook](examples/mercer_demo/mercer_family_family_steward.xlsx)** with eight tabs covering the dashboard, standards and practices, rites of passage, patrimony and household planning, calendar, kin, lineage evidence and privacy. A passed birthday prompts a review. A completion note records a rite.
- **[History guide](examples/mercer_demo/mercer_family_archive/rituals/what_our_history_gives_the_next_generation.md)** with life-stage lessons and a forward plan. Keep documented facts, family lore and proposed lessons distinct.
- **[Portable archive](examples/mercer_demo/mercer_family_archive/README-FOR-THE-NEXT-STEWARD.md)** with a yearly House Book, household pages, a handoff log, co-stewardship guides, a record of setbacks and an annual review. Supports blended, daughter-line and patrilineal families.
- **Calendar and summary** in iCalendar and JSON. Practice notes stay out of the calendar.

<details>
<summary>Browse the fictional Mercer charter, workbook and archive previews</summary>

![Mercer charter with the family motto and five pillars](docs/images/img1_charter.png)
![Mercer workbook with weekly practices, traditions and rites](docs/images/img2_workbook.png)
![Mercer portable archive folders](docs/images/img3_archive.png)

</details>

## Build the full archive

Use Python 3.11 or newer for the following commands. On Windows, use `py` to create the environment and `.venv\Scripts\python.exe` in place of `.venv/bin/python`.

```bash
git clone https://github.com/jaselton/family-culture-steward.git
cd family-culture-steward
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
```

Run the fictional demo, or [browse its generated files](examples/mercer_demo/) first.

```bash
.venv/bin/python engine/family_culture_engine.py \
  --family-name "Mercer Family" \
  --family-json tests/fixtures/mercer_family.json \
  --gedcom tests/fixtures/mercer_family.ged \
  --outdir output/mercer_demo \
  --as-of 2026-12-27 --chronicle-year 2026 --export-archive
```

For your family, replace the name and point to the JSON you saved in the planner. No genealogy file is required.

```bash
.venv/bin/python engine/family_culture_engine.py \
  --family-name "Our Family" \
  --family-json "$HOME/Downloads/family-plan.json" \
  --outdir output/our_family --export-archive
```

Start with `output/our_family/our_family_family_practices.md`. The planner captures practices. The larger engine supplies starter text for missing charter fields. Review those defaults before adopting them. The [input guide](docs/family-plan.md) explains how to add existing records, change the pillars, record completed rites and preserve your work over time.

## Privacy and preservation

The planner and Python engine run on your device. A hosted bot receives what you choose to share with it. Use a redacted excerpt there. Keep real family files outside the repository. The included Mercer and Oakridge examples are fictional.

The saved plan includes **all fields in the input file**, even those the planner does not display. The archive includes a full copy of your merged data. Share only a reviewed extract, especially when living relatives, private reflections or locations of documents are involved.

Back up the source JSON and any handwritten edits before exporting again. Rebuilding the same year replaces generated files, including the workbook and that year’s House Book. The engine preserves existing `STEWARD-HANDOFF.md` and `OUR-HOME.md` pages. Keep sealed years in separate backups.

## Development

```bash
.venv/bin/python -m unittest discover -s tests -v
.venv/bin/python tests/run_validation.py
```

The second command needs LibreOffice Calc (`libreoffice` or `soffice`). It recalculates both fictional workbooks, checks dashboard results, and reads the generated calendars, Word files, Markdown and archive. For the optional offline browser test, install Playwright with `.venv/bin/python -m pip install playwright`, run `.venv/bin/python -m playwright install chromium`, then `.venv/bin/python tests/check_planner.py`.

[Release history](CHANGELOG.md) · [MIT license](LICENSE)
