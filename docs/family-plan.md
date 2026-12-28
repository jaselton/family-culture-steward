# From a family practice to a portable archive

The [offline planner](../start.html) edits family practices. The [Python engine](../engine/family_culture_engine.py) can turn those practices and other family records into a workbook, a charter, a calendar and a yearly archive. Both use the same family JSON file.

## One practice and its first review

```json
{
  "family_name": "Reed Family",
  "family_practices": [
    {
      "pillar": "Hospitality",
      "origin": "Aunt Jo remembers an extra place at Sunday supper. Family recollection.",
      "standard": "A newcomer has a place at our table.",
      "practice": "Invite a neighbor for supper.",
      "occasion": "Sunday supper",
      "mentor": "An aunt",
      "learner": "A younger cousin",
      "teach_back": "Welcome the guest and show the next host how to introduce everyone.",
      "household": "We can host Saturday breakfast and bring a recipe from each side.",
      "review_at": "Over coffee after the next visit",
      "reviews": [
        {
          "date": "2026-05-10",
          "observed": "Our guest works Sunday nights. The cousins made breakfast together instead.",
          "decision": "Adapt",
          "next_step": "Let the cousins host the next breakfast."
        }
      ]
    }
  ]
}
```

Only `practice` is required inside a practice. All other text fields may be omitted. Start without `reviews`. Each note needs a real ISO date, an observation and a decision of `Keep`, `Adapt` or `Retire`. Add a new note to preserve the earlier one. The latest decision through `--as-of` is counted once per practice. On the same date, the last note in the list wins. The House Book’s **What we passed on** section includes only notes for the chosen year through that date. The source JSON retains every note.

**Opening an existing family file** preserves unrelated fields. Save a copy before making changes and keep the newest download. Open a source plan, not a generated summary. The planner edits the practice’s pillar label without rewriting the charter. To change the charter itself, edit `pillars` in the JSON. The [Mercer fixture](../tests/fixtures/mercer_family.json) shows the full format. The [Oakridge fixture](../tests/fixtures/oakridge_starter.json) is a smaller example.

## The optional legacy companion

Use the [reading guide](leaving-a-legacy.md) or begin with an ordinary practice. Enter a shared `mission` in **Purpose** to update the Charter across all practices. The existing `standard` can express the faith or conviction behind an individual choice. All the added practice and review fields are optional strings.

```json
{
  "mission": "We share useful work with our neighbors.",
  "patrimony_ledger": {"holdings": [{"id": "SHOP", "name": "Workshop"}]},
  "family_practices": [{
    "practice_id": "bench",
    "practice": "Host a repair lesson.",
    "duty": "Keep a place for a beginner.",
    "serves": "New learners at the parish.",
    "resource": "A workbench and time to teach.",
    "stewards": "One host invites learners. The other maintains the shop.",
    "learner": "A returning apprentice",
    "entrusted_decision": "Choose a repair to teach.",
    "limits": "The owner supervises safety.",
    "sign_of_help": "A learner repeats the repair unaided.",
    "holding_id": "SHOP",
    "rite_age": "16",
    "reviews": [{
      "date": "2026-11-07",
      "decision": "Adapt",
      "observed": "A neighbor learned to patch a tire.",
      "independent_decision": "The apprentice chose the repair and led the lesson.",
      "benefit": "The neighbor repaired a second tire alone.",
      "still_with_mentor": "The owner invited everyone.",
      "duty_next": "Another branch can teach mending.",
      "next_step": "Offer the apprentice the next round of invitations."
    }]
  }]
}
```

- Use a unique `practice_id` to recognize the same practice in the standards, rites, ledger and House Book. Keep it stable. Link a `holding_id` only to a unique explicit ID in `patrimony_ledger.holdings`. If you have no asset ledger, use the free-text `resource` alone. The planner shows existing holdings and leaves ownership and values alone.
- A text `rite_age` links a practice to a suggested milestone below the rites table. This does not mark a child’s rite complete. The **Beyond the Household** section links the people served to practices reviewed in that volume.
- Use `entrusted_decision` for the offer. Use `independent_decision` only for a decision that actually happened. Name the decision-maker in the note. If nobody acted independently, leave it blank and put the attempt in `observed`. Negative feedback and uncertainty belong in `benefit` too.
- **Plan set up** checks for a calendar entry and a pillar. The succession section reports the latest independent choice through the export date and shows the latest review for that same practice. Its snapshot changes when you regenerate from JSON. The summary counts explicit decision notes, including historical ones, under `legacy_summary.independent_decisions_reported`. It does not measure readiness or assign a score.
- Keep earlier notes. If the activity ends, choose **Retire** and use `duty_next` to capture what the household still wants to carry. The six annual questions in both House Books help each branch decide for itself.

## A household vision

Under **Purpose**, choose a starting point or open the time horizons. You can save a vision before you have chosen a practice. Optional top-level `family_vision` fields are plain text. The dashboard, worksheet and both House Book formats show only the entries you wrote. They describe your hopes at export time.

```json
{
  "family_vision": {
    "year_10": "Run a repair shop together.",
    "year_30": "Make room for another household to lead.",
    "year_100": "Every beginner can find a teacher.",
    "enterprise": "Learn to restore furniture and estimate a job.",
    "formation": "Practice sharing household responsibilities.",
    "institution": "Ask the local school what students need.",
    "absence_plan": "If the usual organizer is away for a year, who could schedule the workshop?",
    "first_step": "Ask a mentor to help with one chair this Saturday."
  }
}
```

**Guide our annual review** presents six prompts individually. Answers enter the same dated note as a normal review. `inherited`, `built` and `absence_result` are optional. Use `absence_plan` for predictions and `absence_result` only for observed results. Skip unknowns. Finish with a date, an observation and Keep, Adapt or Retire. Earlier plans remain usable.

## Empty records and unassessed rates

A household with no ledger starts with blank working rows. Example assets and support arrangements belong in teaching materials. Only enter an actual holding under `patrimony_ledger.holdings` with a name, or a support arrangement under `formation_support_entries` with its agreed purpose. For example, a workshop may have an asset class of `Patrimony — Family Enterprise`. Leave values private. An unvalued ledger or a valued item without a classification makes the share unassessed.

Contact health uses dated contacts through the reference date. Missing or future dates remain unassessed and are excluded from the rate. The workbook shows **Unassessed** for rates with no usable data. JSON `health_score` and `verification_rate` are `null` in that case. A measured zero remains zero. Consumers of earlier numeric summaries should handle null before formatting percentages.

## Recording a rite

```json
{
  "children": [
    {
      "name": "A.",
      "birth_year": 2019,
      "completed_rites": {
        "7": "Packed the garden kit and checked it back in after service day."
      }
    }
  ]
}
```

Use the milestone age as the key. The supported ages are 7, 12, 16, 18, 21, 25 and 30. The workbook uses **REVIEW** for a past target year without a note, **ACTIVE** for this year or next, and **UPCOMING** for later years. A completion note in column K changes the row to **COMPLETED**. Copy workbook edits into the child’s `completed_rites` before the next export. The engine reads the JSON each time. Practice reviews and completed rites are separate records.

## Additional inputs

Run the [README commands](../README.md#build-the-full-archive) with a display name, output directory and at least one input file. The command-line family name takes precedence.

| Option | Use |
| --- | --- |
| `--family-json FILE` | Set the charter, co-stewards, practices, stories, `history_lessons.forward_plan`, children and allied households. The planner can start this file for you. |
| `--gedcom FILE` | Add GEDCOM 5.5 or 5.5.1 lineage and calendar dates. New people with citations start as Probable and those without as Unverified. A citation alone does not establish a proven link. |
| `--family-csv FILE` | Add kin with headers `id,name,branch,relationship,location,channel,last_contact,cadence_days,notes`. Use YYYY-MM-DD for last contact. |
| `--as-of YYYY-MM-DD` | Fix the reference date for the dashboard, practice reviews and age calculations. |
| `--chronicle-year YYYY` | Select the House Book year. Defaults to the reference year. Supply that year’s own chronicle entries and annual review. |
| `--export-archive [DIR]` | Build the portable archive, by default in `<outdir>/<slug>_archive`. Omit this flag for just the worksheet, workbook, charter, calendar and summary. |

## The next year

1. Have the next keeper open a backup without your help. Use `STEWARD-HANDOFF.md` to record what they found, what was missing and who will follow up. Keep access credentials elsewhere.
2. Ask each household what it wants to share. In blended and alliance-house archives, every named allied household has a page in `houses/<branch>/OUR-HOME.md`. Set a stable unique `slug` on each household to keep its folder when the display name changes. Keep private answers in a separate household copy.
3. Save the updated JSON and back up the archive. Choose the new year and export again. Generated files can be replaced. The handoff log and household pages are created only if missing. Leave earlier years sealed.
4. Give each household the copy it agreed to receive. Check that someone there can open it and explain a story’s evidence to the next person.
