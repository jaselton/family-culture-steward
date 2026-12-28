import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from tools import export_grok as grok


class ExportTests(unittest.TestCase):
    def test_packet_matches_profile_skills_and_offline_companion(self):
        with tempfile.TemporaryDirectory() as temp:
            folder = Path(temp)
            files = {name: (grok.ROOT / name).read_bytes() for name in grok.SOURCES}
            files["private/secret.txt"] = b"not public"
            grok.build(files, "example-commit", folder)
            packet = (folder / grok.PACKET).read_text(encoding="utf-8")
            self.assertIn("Leave publication to me", packet)
            self.assertIn("blob/example-commit/start.html", packet)
            self.assertIn("## 17. Independent companion", packet)
            self.assertNotIn("/workspace/", packet)
            with ZipFile(folder / grok.BUNDLE) as bundle:
                self.assertIsNone(bundle.testzip())
                storefront = bundle.read("profile/description.txt").decode()
                onboarding = bundle.read("skills/heritage-getting-started/SKILL.md").decode()
                self.assertLess(len(storefront), 320)
                self.assertNotIn("You are Family", storefront)
                self.assertIn(bundle.read("profile/instructions.md").decode().strip(), onboarding)
                self.assertIn(bundle.read("profile/opening.txt").decode().strip(), onboarding)
                starters = bundle.read("profile/conversation-starters.txt").decode().splitlines()
                self.assertEqual(len(starters), 7)
                for i, path in enumerate(starters, 1):
                    self.assertIn(f"{i}. {path}", onboarding)
                self.assertIn("heritage-getting-started", packet.partition("===== BEGIN")[0])
                self.assertIn("## 18. Building across generations", packet)
                self.assertNotIn("private/secret.txt", bundle.namelist())
                self.assertEqual(bundle.read(grok.PACKET).decode(), packet)
                blocks = [name for name in bundle.namelist() if name.startswith(("profile/", "skills/"))]
                self.assertEqual(len(blocks), 10)
                for name in blocks:
                    content = bundle.read(name).decode()
                    self.assertIn(f"===== BEGIN {name} =====\n{content}===== END {name} =====", packet)
                for name in grok.COMPANION:
                    self.assertEqual(bundle.read("companion/" + name), files[name])
