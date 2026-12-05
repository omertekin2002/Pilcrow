"""`pilcrow export --staged`: refresh companions from the index, as the pilcrow-export pre-commit hook does.

Run with ``python -m unittest discover -s tests -v`` from the project root.
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from pilcrow.extract import extract

try:
    from .test_cli import PROJECT, make_docx, paragraph
except ImportError:  # discovered with -s tests: the directory itself is on sys.path
    from test_cli import PROJECT, make_docx, paragraph  # type: ignore[no-redef]

PROSE, META = ".prose.md", ".meta.json"
FRESH = ": no normalized prose/review changes detected (not a complete document comparison)\n"
NOTHING = "No staged DOCX documents within this scope.\n"


def lines(output: bytes) -> str:
    """Printed output as text, with Windows line endings (print() in text mode) read as newlines."""
    return output.decode("utf-8").replace("\r\n", "\n")


def stage_line(path: str, *names: str, prefix: str = ".pilcrow/") -> str:
    companions = ", ".join(f"{prefix}{path}{name}" for name in names)
    return f"STAGE {path}: {companions}; git add them and commit again\n"


class ExportStagedTests(unittest.TestCase):
    def setUp(self) -> None:
        if shutil.which("git") is None:
            self.skipTest("git is not installed")
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-export-staged-")
        self.addCleanup(self.temp.cleanup)
        base = Path(self.temp.name)
        self.repo = base / "repo"
        self.repo.mkdir()
        self.outside = base / "outside"  # not in any repository: GIT_CEILING_DIRECTORIES stops the search
        self.outside.mkdir()
        self.env = {**os.environ, "GIT_CEILING_DIRECTORIES": str(base)}
        self.env["PYTHONPATH"] = os.pathsep.join((str(PROJECT / "src"), self.env.get("PYTHONPATH", "")))
        for args in (("init", "-q", "-b", "main"), ("config", "user.name", "Pilcrow Test"),
                     ("config", "user.email", "pilcrow@example.invalid"), ("config", "commit.gpgsign", "false"),
                     ("config", "maintenance.auto", "false"), ("config", "gc.auto", "0"),
                     ("config", "core.autocrlf", "false")):
            self.git(*args)

    def git(self, *args: str, cwd: Path | None = None, data: bytes | None = None) -> str:
        result = subprocess.run(["git", *args], cwd=cwd or self.repo, env=self.env, capture_output=True,
                                input=data, timeout=60)
        self.assertEqual(result.returncode, 0, result.stderr)
        return lines(result.stdout)

    def doc(self, path: str, *sentences: str) -> bytes:
        target = self.repo / path
        target.parent.mkdir(parents=True, exist_ok=True)
        make_docx(target, "".join(paragraph(s) for s in sentences))
        return target.read_bytes()

    def pilcrow(self, *args: str | Path, code: int, cwd: Path | None = None) -> subprocess.CompletedProcess[bytes]:
        result = subprocess.run([sys.executable, "-m", "pilcrow", *(str(arg) for arg in args)], cwd=cwd or self.repo,
                                env=self.env, capture_output=True, timeout=120)
        self.assertEqual(result.returncode, code, f"args={args!r}\nstdout={result.stdout!r}\nstderr={result.stderr!r}")
        self.assertNotIn(b"Traceback", result.stderr)
        return result

    def staged(self, *args: str | Path, code: int, cwd: Path | None = None) -> str:
        """Run ``export --staged``, check it left the index alone, and return its stdout."""
        before = self.index()
        result = self.pilcrow("export", "--staged", *args, code=code, cwd=cwd)
        self.assertEqual(self.index(), before, "export --staged changed the index")
        return lines(result.stdout)

    def index(self) -> tuple[str, bytes]:
        """What the index lists, and its bytes, read without refreshing it."""
        listing = subprocess.run(["git", "--no-optional-locks", "ls-files", "--stage"], cwd=self.repo, env=self.env,
                                 capture_output=True, timeout=60).stdout.decode("utf-8")
        index = self.repo / ".git" / "index"
        return listing, index.read_bytes() if index.exists() else b""

    def companion(self, path: str, suffix: str, root: Path | None = None) -> Path:
        return (root or self.repo) / ".pilcrow" / f"{path}{suffix}"

    def expected(self, content: bytes) -> dict[str, bytes]:
        return extract(content).outputs()

    def assert_companions(self, path: str, content: bytes, root: Path | None = None) -> None:
        for suffix, data in self.expected(content).items():
            self.assertEqual(self.companion(path, suffix, root).read_bytes(), data, suffix)

    def commit_with_companions(self, *paths: str) -> None:
        self.pilcrow("export", *paths, code=0)
        self.git("add", "-A")
        self.git("commit", "-q", "-m", "documents with companions")

    def test_a_new_document_is_refused_until_its_companions_are_staged(self) -> None:
        # A repository with no commits yet: the index is compared with nothing.
        content = self.doc("report.docx", "The supplier shall deliver the goods.")
        self.git("add", "report.docx")
        source = (self.repo / "report.docx").stat()
        self.assertEqual(self.staged(code=1), stage_line("report.docx", PROSE, META))
        self.assert_companions("report.docx", content)
        # The work-tree companions are fresh now, but the index does not hold them.
        written = self.companion("report.docx", PROSE).stat().st_mtime_ns
        self.assertEqual(self.staged("--root", ".", code=1), stage_line("report.docx", PROSE, META))
        self.assertEqual(self.companion("report.docx", PROSE).stat().st_mtime_ns, written)
        self.git("add", ".pilcrow")
        self.assertEqual(self.staged(code=0), "FRESH report.docx" + FRESH)
        after = (self.repo / "report.docx").stat()
        self.assertEqual((self.repo / "report.docx").read_bytes(), content)
        self.assertEqual((after.st_mtime_ns, after.st_size), (source.st_mtime_ns, source.st_size))

    def test_one_companion_left_unstaged_is_named(self) -> None:
        self.doc("report.docx", "Text.")
        self.git("add", "report.docx")
        self.staged(code=1)
        self.git("add", str(Path(".pilcrow", "report.docx" + META)))
        self.assertEqual(self.staged(code=1), stage_line("report.docx", PROSE))

    def test_companions_follow_the_staged_version_not_the_working_copy(self) -> None:
        content = self.doc("report.docx", "The staged sentence.")
        self.git("add", "report.docx")
        unstaged = self.doc("report.docx", "The unstaged sentence.")
        self.assertEqual(self.staged(code=1), stage_line("report.docx", PROSE, META))
        self.assert_companions("report.docx", content)
        self.assertIn("The staged sentence.", self.companion("report.docx", PROSE).read_text(encoding="utf-8"))
        self.assertEqual((self.repo / "report.docx").read_bytes(), unstaged)
        # Plain export reads the working copy, so it differs.
        self.pilcrow("export", "report.docx", code=0)
        self.assertIn("The unstaged sentence.", self.companion("report.docx", PROSE).read_text(encoding="utf-8"))

    def test_a_staged_edit_with_stale_staged_companions_is_refreshed(self) -> None:
        self.doc("report.docx", "Payment is due in 30 days.")
        self.commit_with_companions("report.docx")
        content = self.doc("report.docx", "Payment is due in 60 days.")
        self.git("add", "report.docx")
        printed = self.staged(code=1)
        self.assertTrue(printed.startswith("STAGE report.docx: .pilcrow/report.docx.prose.md"), printed)
        self.assert_companions("report.docx", content)
        self.git("add", ".pilcrow")
        self.assertEqual(self.staged(code=0), "FRESH report.docx" + FRESH)

    def test_an_edited_but_staged_companion_is_rewritten_and_named(self) -> None:
        content = self.doc("report.docx", "Text.")
        self.git("add", "report.docx")
        self.staged(code=1)
        self.git("add", ".pilcrow")
        self.companion("report.docx", PROSE).write_bytes(b"edited by hand\n")
        self.assertEqual(self.staged(code=1), stage_line("report.docx", PROSE))
        self.assert_companions("report.docx", content)
        self.assertEqual(self.staged(code=0), "FRESH report.docx" + FRESH)

    def test_a_staged_rename_exports_the_new_path(self) -> None:
        content = self.doc("old.docx", "Renamed text.")
        self.commit_with_companions("old.docx")
        old = {suffix: self.companion("old.docx", suffix).read_bytes() for suffix in (PROSE, META)}
        self.git("mv", "old.docx", "new.docx")
        self.assertEqual(self.staged(code=1), stage_line("new.docx", PROSE, META))
        self.assert_companions("new.docx", content)
        # The old companions are orphans for pilcrow check --all, not for this hook.
        self.assertEqual({suffix: self.companion("old.docx", suffix).read_bytes() for suffix in old}, old)
        self.git("add", ".pilcrow")
        self.assertEqual(self.staged(code=0), "FRESH new.docx" + FRESH)

    def test_unstaged_and_untracked_documents_are_ignored(self) -> None:
        self.doc("tracked.docx", "Committed.")
        self.commit_with_companions("tracked.docx")
        committed = {suffix: self.companion("tracked.docx", suffix).read_bytes() for suffix in (PROSE, META)}
        self.doc("tracked.docx", "Edited but not staged.")
        self.doc("untracked.docx", "Never added.")
        self.doc("~$lock.docx", "A Word lock file.")
        content = self.doc("UPPER.DOCX", "Staged, in capitals.")
        self.git("add", "UPPER.DOCX", "~$lock.docx")
        self.assertEqual(self.staged(code=1), stage_line("UPPER.DOCX", PROSE, META))
        self.assert_companions("UPPER.DOCX", content)
        self.assertFalse(self.companion("untracked.docx", PROSE).exists())
        self.assertFalse(self.companion("~$lock.docx", PROSE).exists())
        self.assertEqual({suffix: self.companion("tracked.docx", suffix).read_bytes() for suffix in committed},
                         committed)

    def test_nothing_staged_and_a_staged_deletion_write_nothing(self) -> None:
        self.assertEqual(self.staged(code=0), NOTHING)
        self.doc("report.docx", "Text.")
        self.commit_with_companions("report.docx")
        self.assertEqual(self.staged(code=0), NOTHING)
        self.git("rm", "-q", "report.docx")
        before = sorted(p.relative_to(self.repo).as_posix() for p in self.repo.rglob("*") if ".git" not in p.parts)
        self.assertEqual(self.staged(code=0), NOTHING)
        after = sorted(p.relative_to(self.repo).as_posix() for p in self.repo.rglob("*") if ".git" not in p.parts)
        self.assertEqual(after, before)

    def test_a_malformed_staged_document_fails_and_the_others_are_still_exported(self) -> None:
        (self.repo / "bad.docx").write_bytes(b"not a zip")
        content = self.doc("good.docx", "Readable.")
        self.git("add", "bad.docx", "good.docx")
        result = self.pilcrow("export", "--staged", code=2)
        self.assertEqual(lines(result.stdout), stage_line("good.docx", PROSE, META))
        self.assertIn("error: bad.docx: ", lines(result.stderr))
        self.assert_companions("good.docx", content)
        self.assertFalse(self.companion("bad.docx", PROSE).exists())

    def test_a_staged_symlink_is_skipped_with_a_note(self) -> None:
        # Staged straight into the index, so the test needs no symlink support on disk.
        oid = self.git("hash-object", "-w", "--stdin", data=b"target.docx").strip()
        self.git("update-index", "--add", "--cacheinfo", f"120000,{oid},link.docx")
        result = self.pilcrow("export", "--staged", code=0)
        self.assertEqual(lines(result.stdout), NOTHING)
        self.assertEqual(lines(result.stderr), "note: skipped link.docx: symlinks are not followed\n")
        self.assertFalse((self.repo / ".pilcrow").exists())

    def test_root_limits_the_scope_and_the_output(self) -> None:
        self.doc("top.docx", "Outside the scope.")
        content = self.doc("sub/inner.docx", "Inside the scope.")
        self.git("add", "-A")
        sub = self.repo / "sub"
        self.assertEqual(self.staged("--root", "sub", code=1), stage_line("inner.docx", PROSE, META))
        self.assert_companions("inner.docx", content, root=sub)
        self.assertFalse((self.repo / ".pilcrow").exists())
        # The default root is the current directory.
        self.assertEqual(self.staged(code=1, cwd=sub), stage_line("inner.docx", PROSE, META))
        self.git("add", "sub/.pilcrow")
        self.assertEqual(self.staged(code=0, cwd=sub), "FRESH inner.docx" + FRESH)
        self.assertFalse((self.repo / ".pilcrow").exists())

    def test_outside_a_repository_is_an_error(self) -> None:
        make_docx(self.outside / "report.docx", paragraph("Text."))
        result = self.pilcrow("export", "--staged", code=2, cwd=self.outside)
        self.assertEqual(result.stdout, b"")
        self.assertIn("is not inside a Git work tree", lines(result.stderr))
        self.assertFalse((self.outside / ".pilcrow").exists())

    def test_usage_errors(self) -> None:
        self.doc("report.docx", "Text.")
        self.git("add", "report.docx")
        for args in (("export", "--staged", "report.docx"), ("export", "--staged", "--all"),
                     ("check", "--staged"), ("check", "--staged", "--all")):
            with self.subTest(args=args):
                result = self.pilcrow(*args, code=2)
                self.assertIn(b"usage:", result.stderr)
        self.assertFalse((self.repo / ".pilcrow").exists())


if __name__ == "__main__":
    unittest.main()
