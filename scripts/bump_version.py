"""Keep package metadata, the CLI version, the README's release pins and the changelog in sync for
patch releases.

`python scripts/bump_version.py` bumps the patch version and prints it. `python
scripts/bump_version.py --notes vX.Y.Z` prints that release's CHANGELOG.md section, the body
of its GitHub release.
"""

import re
import sys
from datetime import date, datetime, timezone
from pathlib import Path

# A README hook (`rev: vX.Y.Z`) or Action (`omertekin2002/Pilcrow@vX.Y.Z`) pin. The tag runs
# to the next space, quote or backtick, so a pin naming another release is never a partial match.
README_PIN = re.compile(r"(rev: |omertekin2002/Pilcrow@)v([^\s\"'`]+)")
# The section that collects changes until the next release, and any release or Unreleased
# section heading (a `## ` line), which ends the section before it.
UNRELEASED = re.compile(r"^## Unreleased[ \t]*$", flags=re.MULTILINE)
SECTION = re.compile(r"^## ", flags=re.MULTILINE)
NO_CHANGES = "No user-facing changes."


def release_changelog(changelog: str, version: str, day: date) -> str:
    """Date the changelog's Unreleased section as release ``version`` and open a new empty one."""
    headings = UNRELEASED.findall(changelog)
    if len(headings) != 1:
        raise ValueError(
            f"Expected CHANGELOG.md to have one '## Unreleased' heading, found {len(headings)}"
        )
    heading = UNRELEASED.search(changelog)
    assert heading is not None
    following = SECTION.search(changelog, heading.end())
    end = following.start() if following else len(changelog)
    body = changelog[heading.end():end]
    if not body.strip():
        body = f"\n\n{NO_CHANGES}\n" + ("\n" if following else "")
    return (
        f"{changelog[:heading.start()]}## Unreleased\n\n## v{version} — {day.isoformat()}"
        f"{body}{changelog[end:]}"
    )


def release_notes(changelog: str, tag: str) -> str:
    """The body of release ``tag``'s changelog section (`## vX.Y.Z — date`), without its heading."""
    heading = re.search(rf"^## {re.escape(tag)} — .*$", changelog, flags=re.MULTILINE)
    if heading is None:
        raise ValueError(f"Expected CHANGELOG.md to have a section for {tag}")
    following = SECTION.search(changelog, heading.end())
    return changelog[heading.end():following.start() if following else len(changelog)].strip() + "\n"


def bump_version(root: Path, today: date | None = None) -> str:
    metadata_path = root / "pyproject.toml"
    module_path = root / "src/pilcrow/__init__.py"
    readme_path = root / "README.md"
    changelog_path = root / "CHANGELOG.md"
    metadata = metadata_path.read_text(encoding="utf-8")
    module = module_path.read_text(encoding="utf-8")
    readme = readme_path.read_text(encoding="utf-8")
    if not changelog_path.is_file():
        raise ValueError("Expected CHANGELOG.md with a '## Unreleased' section")
    changelog = changelog_path.read_text(encoding="utf-8")
    versions = re.findall(r'^version = "([^"]+)"$', metadata, flags=re.MULTILINE)
    if len(versions) != 1:
        raise ValueError("Expected one package version declaration")
    current = versions[0]
    if not re.fullmatch(r"\d+\.\d+\.\d+", current):
        raise ValueError(f"Expected a stable major.minor.patch version, got {current!r}")

    major, minor, patch = map(int, current.split("."))
    version = f"{major}.{minor}.{patch + 1}"
    metadata, metadata_count = re.subn(
        rf'^version = "{re.escape(current)}"$',
        f'version = "{version}"', metadata, flags=re.MULTILINE,
    )
    module, module_count = re.subn(
        rf'^__version__ = "{re.escape(current)}"$',
        f'__version__ = "{version}"', module, flags=re.MULTILINE,
    )
    if metadata_count != 1 or module_count != 1:
        raise ValueError("Expected one matching version declaration in each file")

    pins = {match.group(2) for match in README_PIN.finditer(readme)}
    if not pins:
        raise ValueError("Expected README.md to pin a release in its hook and Action snippets")
    if pins != {current}:
        others = ", ".join(sorted(f"v{pin}" for pin in pins - {current}))
        raise ValueError(f"Expected every README.md pin to name v{current}, found {others}")
    readme = README_PIN.sub(lambda match: f"{match.group(1)}v{version}", readme)
    changelog = release_changelog(
        changelog, version, today or datetime.now(timezone.utc).date(),
    )

    # Every check above passed, so no file is written unless all of them are.
    metadata_path.write_text(metadata, encoding="utf-8")
    module_path.write_text(module, encoding="utf-8")
    readme_path.write_text(readme, encoding="utf-8")
    changelog_path.write_text(changelog, encoding="utf-8")
    return version


if __name__ == "__main__":
    ROOT = Path(__file__).resolve().parents[1]
    if sys.argv[1:2] == ["--notes"] and len(sys.argv) == 3:
        notes = release_notes((ROOT / "CHANGELOG.md").read_text(encoding="utf-8"), sys.argv[2])
        sys.stdout.buffer.write(notes.encode("utf-8"))  # UTF-8 whatever the console encoding
    elif len(sys.argv) == 1:
        print(bump_version(ROOT))
    else:
        sys.exit("usage: bump_version.py [--notes vX.Y.Z]")
