"""Optional browser check. Run with Python, Playwright and Chromium installed."""
import json
import os
import subprocess
import sys
import tempfile
from pathlib import Path

from playwright.sync_api import expect, sync_playwright


ROOT = Path(__file__).resolve().parents[1]


def check_planner(tmp: Path) -> None:
    errors, requests = [], []
    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(channel=os.environ.get("BROWSER_CHANNEL", "chromium"))
        page = browser.new_page(offline=True)
        page.on("pageerror", lambda e: errors.append(str(e)))
        page.on("request", lambda req: requests.append(req.url) if req.url.startswith(("https:", "http:")) else None)
        page.goto((ROOT / "start.html").as_uri())
        page.click("#example")
        assert "kitchen garden" in page.inner_text("article")
        for width in (360, 768, 1366):
            page.set_viewport_size({"width": width, "height": 860})
            assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
        page.click("#clear")
        page.fill("#family", "Reed")
        page.fill("#origin", "A family memory")
        page.fill("#standard", "Everyone can offer a welcome.")
        page.click("#next")
        page.fill("#practice", "Invite a guest to supper.")
        page.fill("#learner", "A cousin")
        page.fill("#teach_back", "Show a younger cousin how to introduce a guest.")
        page.click("#next")
        page.fill("#household", "Host breakfast instead.")
        path = tmp / "family-plan.json"
        with page.expect_download() as first:
            page.click("#save")
        first.value.save_as(path)
        page.click("#clear")
        page.set_input_files("#file", path)
        expect(page.locator("#family")).to_have_value("Reed")
        page.click("nav button:last-child")
        page.fill("#observed", "A cousin brought a friend.")
        page.click("#record")
        assert page.is_visible("#error")
        page.fill("#date", "2026-08-13")
        page.select_option("#decision", "Adapt")
        page.fill("#next_step", "Let our guest choose the menu.")
        page.click("#record")
        page.click("#add")
        page.click("#next")
        page.fill("#practice", "Cook with a neighbor.")
        page.select_option("#which", "0")
        assert "A cousin brought a friend." in page.inner_text("#preview")
        with page.expect_download() as updated:
            page.click("#save")
        updated.value.save_as(path)
        data = json.loads(path.read_text())
        assert len(data["family_practices"]) == 2
        assert data["family_practices"][0]["reviews"][0]["decision"] == "Adapt"
        page.set_input_files("#file", {"name": "bad.json", "mimeType": "application/json", "buffer": b"{}"})
        expect(page.locator("#error")).to_be_visible()
        expect(page.locator("#family")).to_have_value("Reed")
        source = ROOT / "tests/fixtures/mercer_family.json"
        page.set_input_files("#file", source)
        expect(page.locator("#privacy")).to_be_visible()
        with page.expect_download() as roundtrip:
            page.click("#save")
        copy = tmp / "copy.json"
        roundtrip.value.save_as(copy)
        assert json.loads(copy.read_text()) == json.loads(source.read_text(encoding="utf-8"))

        # Read along with any of the four themes, without replacing family data.
        page.click("#clear")
        for index, field in enumerate(("serves", "teach_back", "resource", "entrusted_decision")):
            page.click("nav button:first-child")
            if not page.is_visible("#theme"):
                page.click("#reading summary")
            page.select_option("#theme", index=index)
            page.click("#begin")
            expect(page.locator("#" + field)).to_be_focused()
        page.click("nav button:first-child")
        page.click("#workshop")
        expect(page.locator("#preview")).to_contain_text("fixed a second tire unaided")
        expect(page.locator("#holding_id")).to_have_value("SHOP")
        for width in (360, 768, 1366):
            page.set_viewport_size({"width": width, "height": 800})
            for tab in page.locator("nav button").all():
                tab.click()
                assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
        page.click("#own")
        page.click("#purpose summary")
        page.fill("#mission", "A place for beginners.")
        page.fill("#duty", "Teach repairs.")
        page.fill("#serves", "Newcomers")
        page.fill("#sign_of_help", "A working bicycle.")
        page.click("#next")
        page.fill("#practice", "Open the shop.")
        page.fill("#learner", "A cousin")
        page.click("#enterprise summary")
        page.fill("#resource", "Tools")
        page.fill("#stewards", "We take turns maintaining the tools.")
        page.fill("#practice_id", "repairs")
        page.select_option("#rite_age", "16")
        page.click("#next")
        page.click("#authority summary")
        page.fill("#entrusted_decision", "Pick a repair")
        page.fill("#limits", "An adult checks tools.")
        page.click("#pledge summary")
        expect(page.locator("#statement")).to_contain_text("Newcomers")
        page.click("#next")
        page.select_option("#decision", "Retire")
        page.fill("#date", "2026-12-02")
        page.fill("#observed", "The shop closed.")
        page.fill("#independent_decision", "The cousin chose the tools.")
        page.fill("#benefit", "A visitor repaired a wheel.")
        page.fill("#still_with_mentor", "Invitations")
        page.fill("#duty_next", "Teach at the school.")
        with page.expect_download() as saved:
            page.click("#save")
        legacy = tmp / "legacy-plan.json"
        saved.value.save_as(legacy)
        page.click("#clear")
        page.set_input_files("#file", legacy)
        expect(page.locator("#preview")).to_contain_text("Teach at the school.")
        expect(page.locator("#mission")).to_have_value("A place for beginners.")
        invalid = json.loads(legacy.read_text())
        invalid["family_practices"][0]["holding_id"] = "unknown"
        page.set_input_files("#file", {"name": "broken.json", "mimeType": "application/json",
                                       "buffer": json.dumps(invalid).encode()})
        expect(page.locator("#error")).to_be_visible()
        expect(page.locator("#preview")).to_contain_text("Teach at the school.")

        page.click("#clear")
        page.set_viewport_size({"width": 360, "height": 800})
        page.click("#paths summary")
        assert page.locator("#route option").count() == 7
        page.select_option("#route", index=4)
        page.click("#choose")
        expect(page.locator("#horizon")).to_have_value("enterprise")
        page.fill("#hope", "Learn a trade")
        page.select_option("#horizon", "year_100")
        page.fill("#hope", "Teach beginners")
        assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
        with page.expect_download() as first_vision:
            page.click("#save")
        vision = tmp / "vision.json"
        first_vision.value.save_as(vision)
        assert json.loads(vision.read_text())["family_practices"] == []
        page.set_input_files("#file", vision)
        page.click("#vision summary")
        page.select_option("#horizon", "enterprise")
        expect(page.locator("#hope")).to_have_value("Learn a trade")
        page.click("#next")
        page.fill("#practice", "Offer a workshop")
        page.click("nav button:first-child")
        page.click("#paths summary")
        page.select_option("#route", index=6)
        page.click("#choose")
        for index, response in enumerate(("A trade", "A bench", "A student", "A repair", "", "No one scheduled")):
            expect(page.locator("#progress")).to_contain_text(f"{index+1} of 6")
            expect(page.locator("#reviewForm")).to_be_hidden()
            page.fill("#answer", response)
            assert page.evaluate("document.documentElement.scrollWidth <= innerWidth")
            page.click("#another")
        expect(page.locator("#observed")).to_have_value("A repair")
        expect(page.locator("#independent_decision")).to_have_value("")
        page.fill("#date", "2026-12-25")
        page.select_option("#decision", "Adapt")
        with page.expect_download() as finished:
            page.click("#save")
        finished.value.save_as(vision)
        saved_data = json.loads(vision.read_text())
        assert saved_data["family_vision"]["year_100"] == "Teach beginners"
        assert saved_data["family_practices"][0]["reviews"][0]["absence_result"] == "No one scheduled"
        browser.close()
    assert not errors and not requests, (errors, requests)

    # Generate the archive from the real browser download, without a GEDCOM or a bot.
    result = subprocess.run([
        sys.executable, str(ROOT / "engine/family_culture_engine.py"), "--family-name", "Reed",
        "--family-json", str(path), "--outdir", str(tmp), "--as-of", "2026-12-26", "--export-archive",
    ], check=True, capture_output=True, text=True, timeout=30)
    summary = json.loads(result.stdout)
    assert summary["legacy_summary"]["family_practices"]["adapt"] == 1
    book = tmp / summary["outputs"]["archive_files"]["house_book_md"]
    assert "Let our guest choose the menu." in book.read_text(encoding="utf-8")
    result = subprocess.run([
        sys.executable, str(ROOT / "engine/family_culture_engine.py"), "--family-name", "Workshop",
        "--family-json", str(legacy), "--outdir", str(tmp), "--as-of", "2026-12-26", "--export-archive",
    ], check=True, capture_output=True, text=True, timeout=30)
    summary = json.loads(result.stdout)
    assert summary["legacy_summary"]["independent_decisions_reported"] == 1
    book = (tmp / summary["outputs"]["archive_files"]["house_book_md"]).read_text(encoding="utf-8")
    assert "A visitor repaired a wheel." in book and "Teach at the school." in book
    assert "A place for beginners." in (tmp / "workshop_family_charter_and_stories.md").read_text()
    print("Offline planner, phone and desktop layouts, JSON round trip and House Book export passed.")


if __name__ == "__main__":
    with tempfile.TemporaryDirectory() as temp:
        check_planner(Path(temp))
