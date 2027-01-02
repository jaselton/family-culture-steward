# Family Culture & Heritage Steward

<picture>
  <source media="(prefers-reduced-motion: reduce)" srcset="launch-still.webp">
  <img src="launch.webp" width="100%" alt="Family Culture & Heritage Steward. Put a tradition in the House Book.">
</picture>


*Build a family worthy of inheritance.*

A practical companion for families seeking to cultivate faith, character, productive enterprise, enduring relationships and responsible stewardship across generations.

**What good should still exist in three generations because your family took responsibility for it?**

Start with one story, a difficult choice or a need you see today. Choose work you can do together. Give someone younger a decision they can make, then listen to what they learned. Each new household can carry the responsibility in its own way.

## Start where you are

In the [offline planner](start.html), open **Choose a starting point**. You can start from scratch, explore an inheritance, draft a Charter, prepare someone for adulthood, build a livelihood, read along with the book or conduct an annual review.

A young couple renting an apartment might start by repairing a chair together. In ten years they hope to run a shop. In thirty years someone else might teach there. In a century the shop could be gone and beginners could still find a teacher. [See the exercise](docs/leaving-a-legacy.md#starting-a-household-and-building-a-livelihood). The planner saves a vision even before the first practice.

Under **Review**, choose **Guide our annual review** for one question at a time. Consider what would continue if the usual leader were away for a year. Give a willing backup one decision to try. Record what happened separately from your hopes.

## Reading Johann Kurtz’s *Leaving a Legacy*?

Use the [independent reading companion](docs/leaving-a-legacy.md) at your next meal. Choose one of four conversations about charity, forming children, caring for an inheritance or transferring authority. The exercises are original to this project and unaffiliated with the author. No book, property or family tree is required.

In the [offline planner](start.html), expand the reading conversation under **Purpose** and choose **See the Mercer workshop**. In this fictional exercise the family kept two apprentices during a crisis. Years later an apprentice chooses a repair and teaches a neighbor, who fixes a second tire unaided. The owner still organizes the event. **Who should arrange the next one?**

[Read the six annual questions](docs/leaving-a-legacy.md#six-questions-for-the-house-book) · [Prepare a Grok template update](docs/grok-template.md) · [Explore the five skills](bot_package/)

## Try it at your next family meal

1. **[Get the offline planner](start.html)**. On GitHub, choose **Download raw file** and open the saved `start.html` in your browser. No installation, account or family tree is needed.
2. Choose **See an example** for the fictional Mercer garden or start with your own memory. In **Work**, enter a small job. In **Handoff**, offer a willing learner a decision and open **Read our draft aloud**.
3. **Print this page** makes a keepsake for the selected practice. **Save plan** downloads all your practices in one JSON file. Keep that file private. The planner has no autosave.
4. After you try it, choose **Open a plan** and add a dated note under **Review**. Ask the learner what they would keep, adapt or retire. Save the updated copy.

[See a finished plan](examples/mercer_demo/mercer_family_family_practices.md) · [Read the Annual House Book](examples/mercer_demo/mercer_family_archive/chronicle/2026/house_book_2026.md) · [Use the Grok Bot template](https://x.ai/bot/LTDM5Tl6XYOYa-Wa5clZm) · [Run the Python engine](#build-the-full-archive)

[![The offline family planner and the Mercer workshop keepsake showing the apprentice’s decision and the neighbor’s result](docs/images/planner.png)](start.html)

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
- **[Family Steward Workbook](examples/mercer_demo/mercer_family_family_steward.xlsx)** with eight tabs covering the dashboard, standards and practices, rites of passage, patrimony and household planning, calendar, kin, lineage evidence and privacy. A birthday prompts a review. A completion note records a rite. The dashboard separates plan setup from the last independent decision anyone reported. Section D of the patrimony ledger connects a responsibility to its resources and the person learning to care for them.
- **[History guide](examples/mercer_demo/mercer_family_archive/rituals/what_our_history_gives_the_next_generation.md)** with life-stage lessons and a forward plan. Keep documented facts, family lore and proposed lessons distinct.
- **[Portable archive](examples/mercer_demo/mercer_family_archive/README-FOR-THE-NEXT-STEWARD.md)** with a yearly House Book, household pages, a handoff log, co-stewardship guides, a record of setbacks and an annual review. Supports blended, daughter-line and patrilineal families.
- **Calendar and summary** in iCalendar and JSON. Practice notes stay out of the calendar. Empty ledgers start at zero. [Unassessed rates](docs/family-plan.md#empty-records-and-unassessed-rates) stay distinct from measured zeros.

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

Start with `output/our_family/our_family_family_practices.md`. The planner captures practices and an optional shared mission. The larger engine supplies starter text for missing charter fields. Review those defaults before adopting them. The [input guide](docs/family-plan.md) explains how to add existing records, change the pillars, record completed rites and preserve your work over time.

## Privacy and preservation

The planner and Python engine run on your device. A hosted bot receives what you choose to share with it. Use a redacted excerpt there. Keep real family files outside the repository. The included Mercer and Oakridge examples are fictional.

The saved plan includes **all fields in the input file**, even those the planner does not display. The archive includes a full copy of your merged data. Share only a reviewed extract, especially when living relatives, private reflections or locations of documents are involved.

Back up the source JSON and any handwritten edits before exporting again. Rebuilding the same year replaces generated files, including the workbook and that year’s House Book. The engine preserves existing `STEWARD-HANDOFF.md` and `OUR-HOME.md` pages. Keep sealed years in separate backups.

## Rebuild the bot template

Run `python3 tools/export_grok.py` from a Git checkout to create a single text packet and a ZIP in `output/grok/`. It reads committed sources only and never contacts Grok. The version 13 export embeds the working instructions and seven paths in onboarding so the storefront can stay concise. [Review the field mapping and test prompts](docs/grok-template.md) before publishing.

## Development

```bash
.venv/bin/python -m unittest discover -s tests -v
.venv/bin/python tests/run_validation.py
```

The second command needs LibreOffice Calc (`libreoffice` or `soffice`). It recalculates both fictional workbooks, checks dashboard results, and reads the generated calendars, Word files, Markdown and archive. For the optional offline browser test, install Playwright with `.venv/bin/python -m pip install playwright`, run `.venv/bin/python -m playwright install chromium`, then `.venv/bin/python tests/check_planner.py`.

[Release history](CHANGELOG.md) · [MIT license](LICENSE)
