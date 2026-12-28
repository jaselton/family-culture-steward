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
    print("Offline planner, phone and desktop layouts, JSON round trip and House Book export passed.")


if __name__ == "__main__":
    with tempfile.TemporaryDirectory() as temp:
        check_planner(Path(temp))
