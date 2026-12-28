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

    def test_setup_rites_and_reviews_do_not_prove_a_handoff(self):
        item = {"practice": "Take turns hosting", "entrusted_decision": "Choose the menu.",
                "reviews": [{"date": "2026-03-01", "observed": "We met.", "decision": "Keep"},
                            {"date": "2027-03-01", "observed": "Returned.", "decision": "Adapt",
                             "independent_decision": "Led without help."}]}
        data = {"family_practices": [item], "children": [{"name": "R", "birth_year": 2019,
                "completed_rites": {"7": "Welcomed guests."}}]}
        self.assertEqual(self.run_engine(data)["legacy_summary"]["independent_decisions_reported"], 0)
        self.assertEqual(dict(practices.dashboard(data, AS_OF))["Proposed decision"],
                         "Take turns hosting — Choose the menu.")
        self.assertEqual(len(practices.independent_decisions(data, date(2027, 3, 1))), 1)
        item["reviews"][0]["decision"] = "Retire"
        self.assertNotIn("Proposed decision", dict(practices.dashboard(data, AS_OF)))

    def test_retiring_a_practice_keeps_the_prior_decision_and_the_duty(self):
        item = {"practice": "Repair day", "practice_id": "bench", "duty": "Teach beginners",
                "resource": "Tools", "serves": "Neighborhood learners", "holding_id": "SHOP",
                "rite_age": "16", "entrusted_decision": "=A1", "reviews": [
                    {"date": "2025-04-11", "observed": "Lesson", "decision": "Keep",
                     "independent_decision": "=A2", "benefit": "A tire fixed", "still_with_mentor": "Invitations"},
                    {"date": "2026-09-08", "observed": "Shop closed", "decision": "Retire",
                     "duty_next": "Branch offers a mending table"}]}
        data = {"patrimony_ledger": {"holdings": [{"id": "SHOP", "name": "Shop"}]}, "family_practices": [item]}
        result = self.run_engine(data)
        self.assertEqual(result["legacy_summary"]["independent_decisions_reported"], 1)
        dash = dict(practices.dashboard(data, AS_OF))
        self.assertIn("=A2", dash["Last independent decision"])
        self.assertIn("mending table", dash["Next step for this practice"])
        wb = openpyxl.load_workbook(self.out / "reed_family_steward.xlsx")
        for name, value in [("Patrimony & Household Ledger", "=A2"), ("Rites & Pace Tracker", "=A1")]:
            self.assertEqual(next(c for row in wb[name] for c in row if c.value == value).data_type, "s")
        wb.close()
        hb = self.archive / "chronicle/2026/house_book_2026"
        for text in (hb.with_suffix(".md").read_text(), "\n".join(p.text for p in Document(hb.with_suffix(".docx")).paragraphs)):
            self.assertIn("mending table", text)
            self.assertIn("bench · Repair day", text)
            self.assertIn("Neighborhood learners", text)
            self.assertNotIn("A tire fixed", text)
        self.assertNotIn("Neighborhood learners", (self.out / "reed_family_heritage.ics").read_text())

    def test_invalid_companion_links_and_review_fields(self):
        item = {"practice": "Host", "practice_id": "host"}
        for patch in ({"holding_id": "missing"}, {"rite_age": "14"}, {"serves": []},
                      {"reviews": [{"date": "2026-03-01", "decision": "Keep", "observed": "Tried",
                                    "independent_decision": True}]}):
            with self.subTest(patch=patch):
                self.assertIn("family_practices", self.run_engine({"family_practices": [item | patch]}, success=False))
        self.assertIn("unique", self.run_engine({"family_practices": [item, item]}, success=False))
        self.assertIn("holding_id", self.run_engine({"family_practices": [item | {"holding_id": "shop"}],
                      "patrimony_ledger": {"holdings": [{"id": "shop"}, {"id": "shop"}]}}, success=False))

    def test_vision_only_never_claims_assets_or_evidence(self):
        vision = {"year_10": "Repair furniture", "year_30": "Teach apprentices",
                  "year_100": "Preserve a trade", "formation": "Start a home",
                  "institution": "Partner with a school", "enterprise": "=A1",
                  "absence_plan": "A volunteer may lead", "first_step": "Ask at supper"}
        result = self.run_engine({"family_vision": vision})
        self.assertEqual(result["legacy_summary"]["patrimony_holdings"], 0)
        self.assertEqual(result["legacy_summary"]["formation_support_entries"], 0)
        self.assertEqual(result["legacy_summary"]["independent_decisions_reported"], 0)
        self.assertIsNone(result["cousin_network_summary"]["health_score"])
        self.assertIsNone(result["lineage_summary"]["verification_rate"])
        self.assertEqual(json.loads((self.archive / "lineage/family_data.json").read_text())["family_vision"], vision)
        wb = openpyxl.load_workbook(self.out / "reed_family_steward.xlsx")
        self.assertEqual(next(c for row in wb["Family Dashboard"] for c in row if c.value == "=A1").data_type, "s")
        self.assertFalse(any(str(c.value).startswith(("PAT-", "SUP-")) for c in wb["Patrimony & Household Ledger"]["A"]))
        wb.close()
        book = self.archive / "chronicle/2026/house_book_2026"
        for output in [book.with_suffix(".md").read_text(),
                       "\n".join(p.text for p in Document(book.with_suffix(".docx")).paragraphs),
                       (self.archive / "rituals/family_practices.md").read_text()]:
            for value in vision.values():
                self.assertIn(value, output)

    def test_annual_answers_are_observations_only_for_the_selected_year(self):
        data = {"family_practices": [{"practice": "Repair day", "reviews": [
            {"date": "2026-01-01", "decision": "Adapt", "observed": "Tried a session",
             "inherited": "A family trade", "built": "Learned tool care", "absence_result": "Scheduling stalled"}]}]}
        self.assertEqual(self.run_engine(data)["legacy_summary"]["independent_decisions_reported"], 0)
        text = (self.archive / "chronicle/2026/house_book_2026.md").read_text()
        for term in ("A family trade", "Learned tool care", "Scheduling stalled"):
            self.assertIn(term, text)
            self.assertNotIn(term, str(practices.annual_notes(data, AS_OF, 2025)))

    def test_unknown_contacts_do_not_distort_known_dates(self):
        data = {"cousins": [{"name": "A"}, {"name": "B", "last_contact": "2027-05-01"},
                            {"name": "C", "last_contact": "2026-12-25"},
                            {"name": "D", "last_contact": "2025-01-01"}]}
        kin = self.run_engine(data)["cousin_network_summary"]
        self.assertEqual(kin["health_score"], 0.5)
        self.assertEqual(kin["outreach_status"]["Unassessed"], 2)
        self.assertEqual(kin["overdue_contacts"], ["D"])

    def test_invalid_vision_fails_before_writing(self):
        for vision in (None, [], {"year_100": 100}):
            self.assertIn("family_vision", self.run_engine({"family_vision": vision}, success=False))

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
