"""The pre-commit hooks' file filter.

The hooks themselves, and the fixture repository script, run end to end in the CI enforce job."""

from __future__ import annotations

import re
import unittest
from pathlib import Path

PROJECT = Path(__file__).resolve().parents[1]


def hooks() -> dict[str, str]:
    """Each hook's block of lines in .pre-commit-hooks.yaml, without comments, by its id."""
    text = re.sub(r"\s*#.*", "", (PROJECT / ".pre-commit-hooks.yaml").read_text(encoding="utf-8"))
    blocks = re.split(r"^(?=- id: )", text, flags=re.MULTILINE)
    found = {}
    for block in blocks:
        match = re.match(r"- id: (\S+)\n", block)
        if match:
            found[match.group(1)] = block
    return found


def hook_files_pattern(hook: str = "pilcrow-check") -> re.Pattern[str]:
    patterns = re.findall(r"^\s*files: '([^']*)'$", hooks()[hook], flags=re.MULTILINE)
    if len(patterns) != 1:
        raise AssertionError("expected one single-quoted files: pattern")
    return re.compile(patterns[0])


class HookManifestTests(unittest.TestCase):
    def test_both_hooks_use_the_same_files_pattern(self) -> None:
        self.assertEqual(hook_files_pattern("pilcrow-export").pattern, hook_files_pattern().pattern)

    def test_files_pattern_matches_documents_and_companions(self) -> None:
        # pre-commit applies `files` with re.search to repository-relative,
        # forward-slash paths.
        pattern = hook_files_pattern()
        for path in [
            "report.docx", "REPORT.DOCX", "chapters/Methods and results.Docx",
            ".pilcrow/report.docx.prose.md", ".pilcrow/chapters/x.docx.meta.json",
        ]:
            with self.subTest(path=path):
                self.assertIsNotNone(pattern.search(path))
        for path in [
            "README.md", "report.docx.bak", "notes/report.doc", "docx/readme.txt",
            "sub/.pilcrow/report.docx.prose.md", "x.pilcrow/y",
        ]:
            with self.subTest(path=path):
                self.assertIsNone(pattern.search(path))


if __name__ == "__main__":
    unittest.main()
