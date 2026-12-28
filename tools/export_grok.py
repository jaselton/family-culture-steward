"""Package only public, committed template sources. No Grok login or API needed."""
from __future__ import annotations

import argparse
from io import BytesIO
from pathlib import Path
import re
import subprocess
from zipfile import ZIP_DEFLATED, ZipFile

ROOT = Path(__file__).resolve().parents[1]
PROJECT = "https://github.com/jaselton/family-culture-steward"
BOT = "https://x.ai/bot/LTDM5Tl6XYOYa-Wa5clZm"
SKILLS = (
    "heritage-getting-started", "heritage-charter-and-stories", "heritage-legacy-architecture",
    "heritage-cousin-network", "heritage-lineage-vetter",
)
COMPANION = (
    "start.html", "requirements.txt", "engine/family_practices.py", "engine/family_culture_engine.py",
    "docs/family-plan.md", "docs/leaving-a-legacy.md", "tests/fixtures/mercer_family.json",
    "tests/fixtures/mercer_family.ged", "tests/fixtures/oakridge_starter.json",
)
SOURCES = ("LICENSE", "docs/grok-template.md", "bot_package/profile.md",
           *(f"bot_package/{name}.md" for name in SKILLS), *COMPANION)
PACKET = "Grok-Template-v13.txt"
BUNDLE = "Family-Culture-Steward-Grok-v13.zip"


def build(sources: dict[str, bytes], revision: str, out: Path) -> None:
    def read(path):
        return sources[path].decode("utf-8").strip()

    profile = read("bot_package/profile.md")
    sections = re.split(r"^## (.+)$", profile, flags=re.M)
    fields = dict(zip(sections[1::2], (part.strip() for part in sections[2::2])))
    snapshot = f"{PROJECT}/blob/{revision}"
    instructions = fields["Working instructions"].replace(
        "the opening question above.", "“" + fields["Opening"] + "”"
    )
    instructions += f"""

Offer the offline planner when useful. On GitHub, choose Download raw file and open the saved HTML locally.
[Planner]({snapshot}/start.html) · [Reading guide]({snapshot}/docs/leaving-a-legacy.md) · [Family JSON]({snapshot}/docs/family-plan.md)
"""
    paths = [line.removeprefix("- ") for line in fields["Conversation starters"].splitlines()]
    menu = "\n".join(f"{index}. {label}" for index, label in enumerate(paths, 1))
    config = {
        "profile/name.txt": sections[0].removeprefix("# ").strip(),
        "profile/description.txt": fields["Public description"].replace("*", ""),
        "profile/opening.txt": fields["Opening"],
        "profile/instructions.md": instructions.strip(),
        "profile/conversation-starters.txt": "\n".join(paths),
    }
    for name in SKILLS:
        text = read(f"bot_package/{name}.md")
        if not text.startswith(f"---\nname: {name}\ndescription: "):
            raise ValueError(f"Unexpected skill metadata for {name}")
        if name == "heritage-getting-started":
            # Grok has no separate instructions, opening or starter fields.
            metadata, body = text.split("\n---\n", 1)
            body = body.replace(" If reading this source outside the packaged bot, the full menu and working instructions are in `bot_package/profile.md`.", "")
            text = (metadata + "\n---\n\n# Onboarding instructions\n\n" + instructions.strip()
                    + "\n\n## Seven starting paths\n\n" + menu + "\n\n" + body.lstrip())
        config[f"skills/{name}/SKILL.md"] = text.replace(f"{PROJECT}/blob/main/", snapshot + "/")

    packet = f"""FAMILY CULTURE & HERITAGE STEWARD
Independent Leaving a Legacy companion · {PROJECT}/tree/{revision}

OWNER REQUEST
Prepare a draft update to my existing public template at {BOT}.
Stage version 13 for review only. Use profile/name.txt and ONLY profile/description.txt for the storefront.
Set gettingStarted to heritage-getting-started. Use all five packaged SKILL.md bodies in full.
The instructions, opening and seven paths are embedded in onboarding. The three separate files are
reference copies. Never append them to the public description or put them in memory.
Preserve the existing public version. Do not publish, create another template or update installed bots.
Preserve the template identity, URL, artwork, attribution and unrelated settings.
Avoid creating a duplicate bot. Keep private chats, memories, credentials and files out of this update.
Keep these directions and the license outside the template fields. Preserve every skill in full.
If a field is unsupported or too long, flag it for review before editing or truncating it.
Show the proposed draft and try the fictional Mercer workshop conversation.
If draft editing is unavailable, show the field mapping and leave the live template alone.
Leave publication to me.

"""
    for path, value in config.items():
        packet += f"===== BEGIN {path} =====\n{value}\n===== END {path} =====\n\n"
    packet += "END OF TEMPLATE CONFIGURATION\n\nSource license\n" + read("LICENSE") + "\n"
    guide = (f"[Source snapshot]({PROJECT}/tree/{revision})\n\n" + read("docs/grok-template.md") + "\n")
    out.mkdir(parents=True, exist_ok=True)
    (out / PACKET).write_bytes(packet.encode())
    with ZipFile(out / BUNDLE, "w", compression=ZIP_DEFLATED) as archive:
        archive.writestr(PACKET, packet)
        archive.writestr("READ-ME-FIRST.md", guide)
        archive.writestr("LICENSE", sources["LICENSE"])
        for path, value in config.items():
            archive.writestr(path, value + "\n")
        for path in COMPANION:
            archive.writestr("companion/" + path, sources[path])
        archive.writestr("companion/README.md",
                         f"# Build the full archive\n\n[Project instructions]({PROJECT}/tree/{revision}#build-the-full-archive)\n")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--outdir", type=Path, default=ROOT / "output/grok")
    args = parser.parse_args()
    revision = subprocess.check_output(["git", "rev-parse", "HEAD"], cwd=ROOT, text=True).strip()
    raw = subprocess.check_output(["git", "archive", "--format=zip", revision, "--", *SOURCES], cwd=ROOT)
    with ZipFile(BytesIO(raw)) as archive:
        build({key: archive.read(key) for key in SOURCES}, revision, args.outdir)
    print(f"Exported {revision} to {args.outdir / PACKET} and {args.outdir / BUNDLE}")


if __name__ == "__main__":
    main()
