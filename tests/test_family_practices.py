"""Fast offline tests. Run from the repository root with python -m unittest discover -s tests."""
import json
import subprocess
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path

import openpyxl
from docx import Document

from engine import family_culture_engine as engine
from engine import family_practices as practices


ROOT = Path(__file__).resolve().parents[1]
AS_OF = date(2026, 12, 26)


class FamilyPracticeTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.folder = Path(tmp.name)
        self.input = self.folder / "family.json"
        self.out = self.folder / "out"
        self.archive = self.out / "reed_archive"

    def run_engine(self, data, year=2026, success=True):
        if data is not None:
            self.input.write_text(json.dumps(data), encoding="utf-8")
        result = subprocess.run(
            [sys.executable, str(ROOT / "engine/family_culture_engine.py"),
             "--family-name", "Reed", "--family-json", str(self.input),
             "--outdir", str(self.out), "--export-archive",
             "--as-of", AS_OF.isoformat(), "--chronicle-year", str(year)],
            capture_output=True, text=True, timeout=30,
        )
        if success:
            self.assertEqual(result.returncode, 0, result.stderr)
            return json.loads(result.stdout)
        self.assertEqual(result.returncode, 2)
        self.assertNotIn("Traceback", result.stderr)
        self.assertFalse(self.out.exists())
        return result.stderr

    def test_minimal_input_no_tree_calendar_or_children(self):
        result = self.run_engine({"family_practices": [{"practice": "Set one extra place."}]})
        self.assertEqual(result["legacy_summary"]["family_practices"]["unreviewed"], 1)
        self.assertEqual(result["culture_summary"]["ics_events_exported"], 0)
        self.assertEqual(result["lineage_summary"]["total_entries"], 0)
        guide = (self.archive / "rituals/family_practices.md").read_text(encoding="utf-8")
        self.assertIn("Set one extra place.", guide)
        self.assertIn("Who wants to try it?", guide)
        self.assertIn("Set one extra place.", (self.archive / "rituals/what_our_history_gives_the_next_generation.md").read_text())
        self.assertNotIn("Mercer", guide)
        self.assertTrue((self.archive / "STEWARD-HANDOFF.md").is_file())

    def test_moved_archive_summary_only_points_inside_the_copy(self):
        self.run_engine({"allied_households": [{"household_name": "River House"}]})
        moved = self.archive.rename(self.folder / "backup")
        summary = moved / "lineage/reed_summary.json"
        outputs = json.loads(summary.read_text())["outputs"]
        files = outputs.pop("archive_files")
        for path in [*outputs.values(), *files.values()]:
            for name in path if isinstance(path, list) else [path]:
                self.assertFalse(Path(name).is_absolute())
                target = (summary.parent / name).resolve()
                self.assertTrue(target.is_relative_to(moved.resolve()))
                self.assertTrue(target.exists(), name)

    def test_custom_pillars_and_lore_are_preserved(self):
        self.input.write_text(json.dumps({
            "pillars": [{"pillar": "Hospitality", "standard": "Welcome the stranger."}],
            "forward_plan": {"pillars": [{"pillar": "Hospitality", "next_step": "Set an extra place."}]},
            "stories": [{"ancestor_name": "Lou", "family_lore": "Welcomed travelers.", "evidence_grade": "Probable"}],
        }))
        data = engine.merge_family_data("Reed", None, self.input, None)
        guide = engine.history_lessons_markdown(data)
        self.assertIn("Family lore (unverified) — Welcomed travelers.", guide)
        self.assertIn("**Evidence grade:** Probable", guide)
        sheet = practices.worksheet(data, AS_OF, engine.get_forward_plan(data))
        self.assertIn("Hospitality", sheet)
        self.assertIn("Set an extra place.", sheet)
        self.assertEqual(data["family_practices"], [])

    def test_date_cutoff_year_selection_and_latest_choice(self):
        notes = [
            {"date": "2026-12-27", "decision": "Retire", "observed": "Later account"},
            {"date": "2026-12-26", "decision": "Adapt", "observed": "Current account", "next_step": "Invite a cousin."},
            {"date": "2025-12-01", "decision": "Keep", "observed": "Earlier account"},
        ]
        item = {"practice": "Take turns hosting", "reviews": notes}
        data = {"family_practices": [item]}
        result = self.run_engine(data)
        self.assertEqual(result["legacy_summary"]["family_practices"], {"keep": 0, "adapt": 1, "retire": 0, "unreviewed": 0})
        self.assertEqual(practices.summary(data, date(2027, 1, 1))["retire"], 1)
        hb = self.archive / "chronicle/2026/house_book_2026"
        for text in (hb.with_suffix(".md").read_text(), "\n".join(p.text for p in Document(hb.with_suffix(".docx")).paragraphs)):
            self.assertIn("Current account", text)
            self.assertIn("Invite a cousin.", text)
            self.assertNotIn("Earlier account", text)
            self.assertNotIn("Later account", text)
        raw = json.loads((self.archive / "lineage/family_data.json").read_text())
        self.assertEqual(raw["family_practices"], data["family_practices"])
        self.assertNotIn("Current account", (self.out / "reed_family_heritage.ics").read_text())

    def test_new_year_does_not_replace_household_writing_or_sealed_book(self):
        data = {"allied_households": [{"household_name": "River House"}]}
        result = self.run_engine(data, year=2025)
        pages = [self.out / result["outputs"]["archive_files"]["steward_handoff_md"],
                 self.archive / "houses/river_house/OUR-HOME.md",
                 self.archive / "chronicle/2025/house_book_2025.md"]
        for path in pages:
            self.assertTrue(path.is_file())
            path.write_text("Our own words.")
        self.run_engine(data)
        for path in pages:
            self.assertEqual(path.read_text(), "Our own words.")

    def test_practice_and_rite_notes_are_literal_in_excel(self):
        self.run_engine({"family_practices": [{"practice": "=1+2"}],
                         "children": [{"name": "A", "birth_year": 2014, "completed_rites": {"7": "=A2"}}]})
        workbook = openpyxl.load_workbook(self.out / "reed_family_steward.xlsx")
        self.assertEqual(workbook["Rites & Pace Tracker"]["K7"].data_type, "s")
        cell = next(c for c in workbook["Family Standards & Traditions"]["B"] if c.value == "=1+2")
        self.assertEqual(cell.data_type, "s")
        self.assertEqual(len(workbook.sheetnames), 8)
        workbook.close()

    def test_bad_records_fail_before_writing(self):
        self.assertIn("Input file not found", self.run_engine(None, success=False))
        for invalid in ({}, [{"practice": "  "}], [{"practice": "x", "reviews": "one"}],
                        [{"practice": "x", "reviews": [{"date": "2026-02-29", "decision": "Keep", "observed": "Yes"}]}],
                        [{"practice": "x", "reviews": [{"date": "2026-02-28", "decision": "Done", "observed": "Yes"}]}]):
            with self.subTest(invalid=invalid):
                self.assertIn("family_practices", self.run_engine({"family_practices": invalid}, success=False))
        self.assertIn("completed_rites", self.run_engine({"children": [{"completed_rites": {"7": True}}]}, success=False))


if __name__ == "__main__":
    unittest.main()
