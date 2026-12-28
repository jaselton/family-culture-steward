# Update the Grok template

This export targets the [existing Family Culture & Heritage Steward bot](https://x.ai/bot/LTDM5Tl6XYOYa-Wa5clZm). The family exercises are independent of Johann Kurtz. No affiliation or endorsement is implied.

## Prepare a draft

Attach **Grok-Legacy-Template-Update.txt** in the conversation you use to manage your template. It includes draft-only directions, five complete skills and the profile fields. Review the proposed changes before publishing. A text packet is a transfer format. It cannot edit your public bot by itself.

If your editor requires manual entry, extract **Family-Culture-Steward-Grok-Legacy.zip**. Use the files below. Keep the original template identity and save a copy of the previous version.

| File | Destination |
| --- | --- |
| `profile/name.txt` and `profile/description.txt` | Public name and short description |
| `profile/instructions.md` | Working instructions |
| `profile/opening.txt` | Fallback first question |
| `profile/conversation-starters.txt` | Suggested prompts, one per line |
| `skills/<name>/SKILL.md` | Replace the matching skill in full, retaining its name and metadata |

If opening or starter fields are unavailable, keep the opening in the instructions and use the starters for testing. Check for truncation in every field, especially section 17 of the legacy skill. Never paste the whole packet into the public description. No integrations, personal files or scheduled tasks are needed.

## Review the draft privately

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
