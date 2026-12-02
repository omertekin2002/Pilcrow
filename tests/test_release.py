"""Release version changes must agree with the installed CLI."""

import tempfile
import unittest
from pathlib import Path

from scripts.bump_version import bump_version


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

    def files(self) -> tuple[bytes, bytes, bytes]:
        return (self.metadata.read_bytes(), self.module.read_bytes(), self.readme.read_bytes())

    def write_versions(self, package: str, cli: str, readme: str | None = None) -> None:
        self.metadata.write_text(
            f'[project]\nname = "pilcrow-docx"\nversion = "{package}"\n',
            encoding="utf-8",
        )
        self.module.write_text(f'__version__ = "{cli}"\n', encoding="utf-8")
        self.readme.write_text(
            readme_with_pins(package) if readme is None else readme, encoding="utf-8",
        )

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
