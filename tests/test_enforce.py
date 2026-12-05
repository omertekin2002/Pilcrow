"""The pre-commit hook's file filter and the fixture repository CI self-tests use."""

from __future__ import annotations

import os
import re
import subprocess
import sys
import tempfile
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
    def test_manifest_has_the_check_and_the_opt_in_export_hook(self) -> None:
        self.assertEqual(sorted(hooks()), ["pilcrow-check", "pilcrow-export"])

    def test_check_hook_runs_the_read_only_check_without_filenames(self) -> None:
        text = hooks()["pilcrow-check"]
        self.assertIn("  entry: pilcrow check --all --root .\n", text)
        self.assertIn("  language: python\n", text)
        self.assertIn("  pass_filenames: false\n", text)
        self.assertNotIn("export", text)

    def test_export_hook_exports_from_the_index_without_filenames(self) -> None:
        text = hooks()["pilcrow-export"]
        self.assertIn("  name: pilcrow export (staged)\n", text)
        self.assertIn("  entry: pilcrow export --staged --root .\n", text)
        self.assertIn("  language: python\n", text)
        self.assertIn("  pass_filenames: false\n", text)
        # Runs on every commit: pre-commit's file filter never sees a deleted DOCX.
        self.assertIn("  always_run: true\n", text)
        self.assertNotIn("--all", text)

    def test_check_hook_runs_only_for_documents_and_companions(self) -> None:
        self.assertIn("  always_run: false\n", hooks()["pilcrow-check"])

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


class FixtureRepoTests(unittest.TestCase):
    def setUp(self) -> None:
        temp = tempfile.TemporaryDirectory(prefix="pilcrow-fixture-test-")
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name) / "fixture"
        self.env = {**os.environ}
        self.env["PYTHONPATH"] = os.pathsep.join(
            (str(PROJECT / "src"), self.env.get("PYTHONPATH", "")),
        )

    def run_python(self, *args: str | Path) -> subprocess.CompletedProcess[str]:
        return subprocess.run(
            [sys.executable, *map(str, args)], capture_output=True, text=True,
            env=self.env, check=False,
        )

    def check(self) -> subprocess.CompletedProcess[str]:
        return self.run_python("-m", "pilcrow", "check", "--all", "--root", self.root)

    def test_fresh_fixture_passes_and_stale_fixture_fails(self) -> None:
        script = PROJECT / "scripts" / "make_fixture_repo.py"
        made = self.run_python(script, self.root)
        self.assertEqual(made.returncode, 0, made.stderr)
        status = subprocess.run(
            ["git", "-C", str(self.root), "status", "--porcelain"],
            capture_output=True, text=True, check=True,
        )
        self.assertEqual(status.stdout, "", "fresh fixture should be fully committed")
        result = self.check()
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)

        made = self.run_python(script, self.root, "--stale")
        self.assertEqual(made.returncode, 0, made.stderr)
        result = self.check()
        self.assertEqual(result.returncode, 1, result.stdout + result.stderr)
        self.assertIn("report.docx", result.stdout + result.stderr)

    def test_commit_adds_an_edited_fresh_document(self) -> None:
        script = PROJECT / "scripts" / "make_fixture_repo.py"
        for args in ((), ("--commit",)):
            made = self.run_python(script, self.root, *args)
            self.assertEqual(made.returncode, 0, made.stderr)
        log = subprocess.run(["git", "-C", str(self.root), "log", "--format=%s"],
                             capture_output=True, text=True, check=True)
        self.assertEqual(len(log.stdout.splitlines()), 2)
        status = subprocess.run(["git", "-C", str(self.root), "status", "--porcelain"],
                                capture_output=True, text=True, check=True)
        self.assertEqual(status.stdout, "")
        result = self.check()
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        prose = (self.root / ".pilcrow" / "report.docx.prose.md").read_text(encoding="utf-8")
        self.assertIn("now says something else", prose)

    def test_new_stages_a_second_document_without_companions(self) -> None:
        script = PROJECT / "scripts" / "make_fixture_repo.py"
        for args in ((), ("--new",)):
            made = self.run_python(script, self.root, *args)
            self.assertEqual(made.returncode, 0, made.stderr)
        status = subprocess.run(["git", "-C", str(self.root), "status", "--porcelain"],
                                capture_output=True, text=True, check=True)
        self.assertEqual(status.stdout, "A  notes.docx\n")
        result = self.run_python("-m", "pilcrow", "export", "--staged", "--root", self.root)
        self.assertEqual(result.returncode, 1, result.stdout + result.stderr)
        self.assertIn("STAGE notes.docx: ", result.stdout)

    def test_rename_and_delete_stage_the_documents_without_their_companions(self) -> None:
        script = PROJECT / "scripts" / "make_fixture_repo.py"
        for args in ((), ("--new",)):
            made = self.run_python(script, self.root, *args)
            self.assertEqual(made.returncode, 0, made.stderr)
        exported = self.run_python("-m", "pilcrow", "export", "--all", "--root", self.root)
        self.assertEqual(exported.returncode, 0, exported.stdout + exported.stderr)
        git = ["git", "-C", str(self.root), "-c", "user.name=Pilcrow fixture", "-c", "user.email=fixture@example.invalid",
               "-c", "commit.gpgsign=false", "-c", "core.hooksPath=/dev/null"]
        subprocess.run([*git, "add", "--all"], check=True)
        subprocess.run([*git, "commit", "-q", "-m", "notes"], check=True)
        for args, expected in ((("--rename",), "A  \"notes v2.docx\"\nD  notes.docx\n"),
                               (("--delete",), "D  report.docx\n")):
            made = self.run_python(script, self.root, *args)
            self.assertEqual(made.returncode, 0, made.stderr)
            status = subprocess.run([*git, "status", "--porcelain", "--no-renames"],
                                    capture_output=True, text=True, check=True)
            self.assertEqual(status.stdout, expected)
            result = self.run_python("-m", "pilcrow", "export", "--staged", "--root", self.root)
            self.assertEqual(result.returncode, 1, result.stdout + result.stderr)
            self.assertIn("REMOVE ", result.stdout)
            subprocess.run([*git, "add", "--all"], check=True)
            subprocess.run([*git, "commit", "-q", "-m", " ".join(args)], check=True)
            result = self.check()
            self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        prose = (self.root / ".pilcrow" / "notes v2.docx.prose.md").read_text(encoding="utf-8")
        self.assertIn("The last sentence of the notes has changed.", prose)

    def test_refuses_a_non_empty_directory(self) -> None:
        self.root.mkdir()
        (self.root / "keep.txt").write_text("x", encoding="utf-8")
        made = self.run_python(PROJECT / "scripts" / "make_fixture_repo.py", self.root)
        self.assertNotEqual(made.returncode, 0)
        self.assertEqual(sorted(p.name for p in self.root.iterdir()), ["keep.txt"])


if __name__ == "__main__":
    unittest.main()
