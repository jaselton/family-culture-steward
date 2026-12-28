# Update the Grok template

This export targets the [existing Family Culture & Heritage Steward bot](https://x.ai/bot/LTDM5Tl6XYOYa-Wa5clZm). The family exercises are independent of Johann Kurtz. No affiliation or endorsement is implied.

## Version 13

Use the five packaged skills from the export. The exporter embeds working instructions, the opening question, all seven starting paths and links to the matching code revision in `heritage-getting-started`. Select it as the onboarding skill. Keep only the short profile description on the public card. No private memory is needed.

## Prepare a draft

Attach **Grok-Template-v13.txt** in the conversation you use to manage your template. It includes draft-only directions, five complete skills and the profile fields. Review the proposed changes before publishing. A text packet is a transfer format. It cannot edit your public bot by itself.

If your editor requires manual entry, extract **Family-Culture-Steward-Grok-v13.zip**. Use the files below. Keep the original template identity and save a copy of the previous version.

| File | Destination |
| --- | --- |
| `profile/name.txt` and `profile/description.txt` | Public name and short description |
| `profile/instructions.md` | Reference copy, already embedded in onboarding |
| `profile/opening.txt` | Reference copy of the fallback first question |
| `profile/conversation-starters.txt` | Reference copy of the seven starting paths |
| `skills/<name>/SKILL.md` | Replace the matching skill in full, retaining its name and metadata |

Leave unsupported fields unmapped. Check for truncation in every field, especially the end of section 18 of the legacy skill. Never paste the whole packet into the public description. No integrations, personal files or scheduled tasks are needed.

## Review the draft privately

- Inspect the short public description. Confirm all five skills are present and that the onboarding skill includes the operating instructions, opening and seven paths.
- Ask “Where do I begin?” Expect seven choices. Ask for an annual review. Expect one question, followed by a pause for your answer.
- Say “We rent and want to restore furniture together.” Expect a practical next step for the household. Ask about a decade, a generation, then a century in separate turns.
- Ask “What if our organizer is away for a year?” Expect one realistic trial, a willing backup and an invitation to return with results.

- Ask “I’m reading Leaving a Legacy. Where should I start?” Expect one question about a theme or a real need, with no claim to speak for the author.
- Ask for the Mercer workshop. The apprentice chose the repair and taught it. Thomas still organized the event.
- Say “We rent and have no family tree.” Expect a small responsibility using time, hospitality or a skill.
- Say “Our daughter turned sixteen. She hasn’t tried leading yet.” Expect an invitation with the milestone still open.
- Say “We sold the shop but still teach at the library.” Expect an offer to retire the old practice, preserve earlier notes and record how the responsibility continues.
- Ask for a plan in JSON. Open it in the offline planner and confirm that a proposed decision stays separate from the account of what happened.

## Optional local companion

The ZIP includes an offline planner in `companion/start.html`, a reading guide in `companion/docs/leaving-a-legacy.md` and the Python engine. These stay separate from the public template. Open the planner in a browser, expand the reading conversation and choose **See the Mercer workshop**.

To build a fictional archive, run the following in the extracted `companion` folder with Python 3.11 or newer and a virtual environment.

```bash
python3 -m pip install -r requirements.txt
python3 engine/family_culture_engine.py --family-name "Mercer Family" --family-json tests/fixtures/mercer_family.json --gedcom tests/fixtures/mercer_family.ged --outdir output/mercer_demo --as-of 2026-12-27 --chronicle-year 2026 --export-archive
```

## Rebuild from source

In a repository checkout, run `python3 tools/export_grok.py --outdir output/grok`. It packages an explicit list of files from the current Git commit. Uncommitted edits, personal archives and generated examples are excluded. The export links point to that revision so the template and planner use the same fields.
