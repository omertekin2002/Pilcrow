"""Release version changes must agree with the installed CLI."""

import re
import subprocess
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path

from scripts.bump_version import bump_version, release_notes

ROOT = Path(__file__).resolve().parents[1]
DAY = date(2026, 12, 5)
# A changelog shaped like the real one: an Unreleased section, then dated releases.
CHANGELOG = (
    "# Changelog\n\nIntro mentioning ## Unreleased inline.\n\n"
    "## Unreleased\n\n### Fixed\n\n- A fix ([#9](https://example.test/9)).\n\n"
    "### Upgrading\n\n- Documents with tables: rows read as one line.\n\n"
    "## v0.1.11 — 2026-12-02\n\n### Added\n\n- Something.\n"
)
RELEASE_HEADING = re.compile(r"^## v(\d+)\.(\d+)\.(\d+) — (\d{4}-\d{2}-\d{2})$", flags=re.MULTILINE)


def readme_with_pins(version: str) -> str:
    """A README shaped like the real one: hook and Action pins between unrelated version text."""
    return (
        "# Pilcrow\n\n`--rev` first shipped in v0.1.8; python-version: \"3.12\".\n\n"
        "```yaml\n  - repo: https://github.com/omertekin2002/Pilcrow\n"
        f"    rev: v{version}\n```\n\n"
        f"```yaml\n      - uses: omertekin2002/Pilcrow@v{version}\n"
        "      - uses: actions/checkout@v7\n```\n\n"
        f"Pin `omertekin2002/Pilcrow@v{version}` as above.\n"
    )


class ReleaseTests(unittest.TestCase):
    def setUp(self) -> None:
        temp = tempfile.TemporaryDirectory(prefix="pilcrow-release-test-")
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.metadata = self.root / "pyproject.toml"
        self.module = self.root / "src/pilcrow/__init__.py"
        self.module.parent.mkdir(parents=True)
        self.readme = self.root / "README.md"
        self.changelog = self.root / "CHANGELOG.md"

    def files(self) -> tuple[bytes, ...]:
        paths = [self.metadata, self.module, self.readme, self.changelog]
        return tuple(path.read_bytes() for path in paths if path.exists())

    def write_versions(self, package: str, cli: str, readme: str | None = None) -> None:
        self.metadata.write_text(
            f'[project]\nname = "pilcrow-docx"\nversion = "{package}"\n',
            encoding="utf-8",
        )
        self.module.write_text(f'__version__ = "{cli}"\n', encoding="utf-8")
        self.readme.write_text(
            readme_with_pins(package) if readme is None else readme, encoding="utf-8",
        )
        self.changelog.write_text(CHANGELOG, encoding="utf-8")

    def test_bumps_both_versions_and_preserves_other_metadata(self) -> None:
        self.write_versions("0.1.9", "0.1.9")
        self.assertEqual(bump_version(self.root), "0.1.10")
        self.assertEqual(
            self.metadata.read_text(encoding="utf-8"),
            '[project]\nname = "pilcrow-docx"\nversion = "0.1.10"\n',
        )
        self.assertEqual(
            self.module.read_text(encoding="utf-8"), '__version__ = "0.1.10"\n',
        )
        self.assertEqual(bump_version(self.root), "0.1.11")

    def test_rejects_mismatch_and_prerelease_without_writing(self) -> None:
        for package, cli in [("0.1.0", "0.2.0"), ("0.1.0rc1", "0.1.0rc1")]:
            with self.subTest(package=package, cli=cli):
                self.write_versions(package, cli)
                before = self.files()
                with self.assertRaises(ValueError):
                    bump_version(self.root)
                self.assertEqual(self.files(), before)

    def test_bumps_readme_pins_and_leaves_other_readme_text_identical(self) -> None:
        self.write_versions("0.1.11", "0.1.11")
        self.assertEqual(bump_version(self.root), "0.1.12")
        self.assertEqual(self.readme.read_text(encoding="utf-8"), readme_with_pins("0.1.12"))

    def test_rejects_missing_or_mismatched_readme_pins_without_writing(self) -> None:
        cases = {
            "no pin": "# Pilcrow\n\nNo snippets here; v0.1.11 is only prose.\n",
            "older pin": readme_with_pins("0.1.11").replace("rev: v0.1.11", "rev: v0.1.8"),
            "prefix of the version": readme_with_pins("0.1.11").replace(
                "Pilcrow@v0.1.11\n", "Pilcrow@v0.1.1\n",
            ),
            "longer version": readme_with_pins("0.1.11").replace(
                "rev: v0.1.11", "rev: v0.1.111",
            ),
        }
        for name, readme in cases.items():
            with self.subTest(name):
                self.write_versions("0.1.11", "0.1.11", readme)
                before = self.files()
                with self.assertRaisesRegex(ValueError, "README.md"):
                    bump_version(self.root)
                self.assertEqual(self.files(), before)

    def test_rejects_a_missing_readme_without_writing(self) -> None:
        self.write_versions("0.1.11", "0.1.11")
        self.readme.unlink()
        before = (self.metadata.read_bytes(), self.module.read_bytes())
        with self.assertRaises(FileNotFoundError):
            bump_version(self.root)
        self.assertEqual((self.metadata.read_bytes(), self.module.read_bytes()), before)

    def test_dates_the_unreleased_section_and_opens_an_empty_one(self) -> None:
        self.write_versions("0.1.11", "0.1.11")
        self.assertEqual(bump_version(self.root, DAY), "0.1.12")
        self.assertEqual(
            self.changelog.read_text(encoding="utf-8"),
            CHANGELOG.replace(
                "## Unreleased\n\n### Fixed", "## Unreleased\n\n## v0.1.12 — 2026-12-05\n\n### Fixed",
            ),
        )
        # The next release finds the new Unreleased section empty.
        self.assertEqual(bump_version(self.root, date(2026, 12, 6)), "0.1.13")
        self.assertIn(
            "## Unreleased\n\n## v0.1.13 — 2026-12-06\n\nNo user-facing changes.\n\n"
            "## v0.1.12 — 2026-12-05\n\n### Fixed\n",
            self.changelog.read_text(encoding="utf-8"),
        )

    def test_an_empty_unreleased_section_reads_no_user_facing_changes(self) -> None:
        cases = {
            "before a release": (
                "# Changelog\n\n## Unreleased\n\n\n## v0.1.11 — 2026-12-02\n\n- Old.\n",
                "# Changelog\n\n## Unreleased\n\n## v0.1.12 — 2026-12-05\n\n"
                "No user-facing changes.\n\n## v0.1.11 — 2026-12-02\n\n- Old.\n",
            ),
            "at the end": (
                "# Changelog\n\n## Unreleased\n",
                "# Changelog\n\n## Unreleased\n\n## v0.1.12 — 2026-12-05\n\n"
                "No user-facing changes.\n",
            ),
        }
        for name, (before, after) in cases.items():
            with self.subTest(name):
                self.write_versions("0.1.11", "0.1.11")
                self.changelog.write_text(before, encoding="utf-8")
                bump_version(self.root, DAY)
                self.assertEqual(self.changelog.read_text(encoding="utf-8"), after)

    def test_rejects_a_missing_changelog_or_unreleased_heading_without_writing(self) -> None:
        cases = {
            "no CHANGELOG.md": None,
            "no Unreleased heading": CHANGELOG.replace("## Unreleased\n", "## Next\n"),
            "Unreleased only inline": CHANGELOG.replace("## Unreleased\n", "Unreleased\n"),
            "two Unreleased headings": "## Unreleased\n\n" + CHANGELOG,
        }
        for name, changelog in cases.items():
            with self.subTest(name):
                self.write_versions("0.1.11", "0.1.11")
                if changelog is None:
                    self.changelog.unlink()
                else:
                    self.changelog.write_text(changelog, encoding="utf-8")
                before = self.files()
                with self.assertRaisesRegex(ValueError, "CHANGELOG.md"):
                    bump_version(self.root, DAY)
                self.assertEqual(self.files(), before)
                self.assertEqual(self.changelog.exists(), changelog is not None)

    def test_release_notes_are_the_versions_section_without_its_heading(self) -> None:
        changelog = CHANGELOG.replace(
            "## Unreleased\n\n### Fixed", "## Unreleased\n\n## v0.1.12 — 2026-12-05\n\n### Fixed",
        ) + "\n## v0.1.1 — 2026-11-05\n\n- First.\n"
        self.assertEqual(
            release_notes(changelog, "v0.1.12"),
            "### Fixed\n\n- A fix ([#9](https://example.test/9)).\n\n"
            "### Upgrading\n\n- Documents with tables: rows read as one line.\n",
        )
        self.assertEqual(release_notes(changelog, "v0.1.11"), "### Added\n\n- Something.\n")
        # v0.1.1 is not a prefix match for v0.1.11, nor the other way round.
        self.assertEqual(release_notes(changelog, "v0.1.1"), "- First.\n")
        with self.assertRaisesRegex(ValueError, "v0.1.13"):
            release_notes(changelog, "v0.1.13")

    def test_notes_command_prints_a_section_of_the_real_changelog(self) -> None:
        result = subprocess.run(
            [sys.executable, str(ROOT / "scripts/bump_version.py"), "--notes", "v0.1.1"],
            capture_output=True, check=True,
        )
        self.assertIn("First release on PyPI", result.stdout.decode("utf-8"))


class RealChangelogTests(unittest.TestCase):
    def setUp(self) -> None:
        self.changelog = (ROOT / "CHANGELOG.md").read_text(encoding="utf-8")
        self.releases = RELEASE_HEADING.findall(self.changelog)

    def test_starts_with_unreleased_then_the_current_version(self) -> None:
        sections = re.findall(r"^## (.*)$", self.changelog, flags=re.MULTILINE)
        self.assertEqual(sections[0], "Unreleased")
        version = re.search(
            r'^version = "([^"]+)"$', (ROOT / "pyproject.toml").read_text(encoding="utf-8"),
            flags=re.MULTILINE,
        )
        assert version is not None
        self.assertTrue(sections[1].startswith(f"v{version.group(1)} — "), sections[1])
        # Every section after Unreleased is a dated release.
        self.assertEqual(len(sections) - 1, len(self.releases))

    def test_releases_are_in_strictly_descending_version_and_date_order(self) -> None:
        versions = [tuple(map(int, release[:3])) for release in self.releases]
        self.assertEqual(versions, sorted(versions, reverse=True))
        self.assertEqual(len(set(versions)), len(versions))
        dates = [date.fromisoformat(release[3]) for release in self.releases]
        self.assertEqual(dates, sorted(dates, reverse=True))
        self.assertEqual(versions[-1], (0, 1, 1))
