"""`pilcrow review OLD_DIR NEW_DIR`: every DOCX that differs between two folders, with no Git.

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

try:
    from .test_cli import PROJECT, make_docx, paragraph
    from .test_review_all import CLAUSES, LIKELY, NONE
except ImportError:  # discovered with -s tests: the directory itself is on sys.path
    from test_cli import PROJECT, make_docx, paragraph  # type: ignore[no-redef]
    from test_review_all import CLAUSES, LIKELY, NONE  # type: ignore[no-redef]


def shown(*parts: str) -> str:
    """A path as a report names it: the folder as given, joined with the path inside it, in native form."""
    return str(Path(*parts))


class ReviewFoldersTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-review-dirs-")
        self.addCleanup(self.temp.cleanup)
        self.base = Path(self.temp.name)
        self.old = self.base / "old"
        self.new = self.base / "new"
        self.old.mkdir()
        self.new.mkdir()
        self.outside = self.base / "outside"
        self.outside.mkdir()
        self.env = {**os.environ, "GIT_CEILING_DIRECTORIES": str(self.base)}
        self.env["PYTHONPATH"] = os.pathsep.join((str(PROJECT / "src"), self.env.get("PYTHONPATH", "")))
        if os.name == "posix":  # no git on the PATH at all: a folder review never needs it
            empty = self.base / "bin"
            empty.mkdir()
            self.env["PATH"] = str(empty)

    def doc(self, folder: Path, path: str, *sentences: str) -> None:
        target = folder / path
        target.parent.mkdir(parents=True, exist_ok=True)
        make_docx(target, "".join(paragraph(s) for s in sentences))

    def pilcrow(self, *args: str | Path, code: int) -> subprocess.CompletedProcess[bytes]:
        result = subprocess.run([sys.executable, "-m", "pilcrow", *(str(arg) for arg in args)], cwd=self.base,
                                env=self.env, capture_output=True, timeout=120)
        self.assertEqual(result.returncode, code, f"args={args!r}\nstdout={result.stdout!r}\nstderr={result.stderr!r}")
        self.assertNotIn(b"Traceback", result.stderr)
        return result

    def out(self, *args: str | Path, code: int) -> str:
        return self.pilcrow("review", *args, code=code).stdout.decode("utf-8")

    def state(self) -> list[tuple[str, int, int]]:
        """Every file, folder and link below the temporary folder with its size and mtime, links not followed."""
        listing = []
        for directory, dirs, files in os.walk(self.base, followlinks=False):
            for name in sorted(dirs + files):
                item = Path(directory) / name
                info = item.lstat()
                listing.append((item.relative_to(self.base).as_posix(), info.st_size, info.st_mtime_ns))
        return sorted(listing)

    def link(self, path: Path, target: Path) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        try:
            path.symlink_to(target, target_is_directory=target.is_dir())
        except OSError as exc:  # Windows without the symlink privilege
            self.skipTest(f"cannot create a symlink: {exc}")

    def body(self, report: str) -> str:
        """A report without its header line, which names the sides as each form spells them."""
        return report.split("\n", 1)[1]

    def test_identical_or_empty_trees_change_nothing(self) -> None:
        self.assertEqual(self.out("old", "new", code=0), NONE)
        self.assertEqual(self.out("--format", "markdown", "old", "new", code=0), NONE)
        for folder in (self.old, self.new):
            self.doc(folder, "sub/a.docx", "Same text.")
            # A corrupt document that is byte-identical on both sides is never read as a document.
            (folder / "corrupt.docx").write_bytes(b"not a zip at all")
            (folder / "notes.txt").write_text("not a document\n", encoding="utf-8")
        (self.new / "notes.txt").write_text("changed, but still not a document\n", encoding="utf-8")
        result = self.pilcrow("review", "old", "new", code=0)
        self.assertEqual(result.stdout.decode("utf-8"), NONE)
        self.assertEqual(result.stderr, b"")

    def test_changed_added_and_removed_documents_in_path_order(self) -> None:
        self.doc(self.old, "docs/a.docx", "The supplier shall deliver the goods within 30 days.", "Payment is due.")
        self.doc(self.old, "docs/b.docx", "Unchanged.")
        self.doc(self.old, "docs/d.docx", "To be removed.")
        shutil.copytree(self.old, self.new, dirs_exist_ok=True)
        self.doc(self.new, "docs/a.docx", "The supplier may deliver the goods within 60 days.", "Payment is due.")
        self.doc(self.new, "docs/c.docx", "A new document.")
        (self.new / "docs" / "d.docx").unlink()
        before = self.state()
        printed = self.out("old", "new", code=1)
        self.assertEqual(self.state(), before)  # bytes and mtimes of both trees
        for folder in (self.base, self.old, self.new):
            self.assertFalse((folder / ".pilcrow").exists())
        # a's report is the one reviewing the two files directly prints, after its header.
        single = self.out(Path("old", "docs", "a.docx"), Path("new", "docs", "a.docx"), code=1)
        old_a, new_a = shown("old", "docs", "a.docx"), shown("new", "docs", "a.docx")
        self.assertEqual(printed, f"Review: {old_a} → {new_a}\n" + self.body(single)
                         + f"\nAdded: {shown('new', 'docs', 'c.docx')}\n\nRemoved: {shown('old', 'docs', 'd.docx')}\n")
        self.assertNotIn("b.docx", printed)
        # The folders are named as given, absolute here.
        printed = self.out(self.old, self.new, code=1)
        self.assertTrue(printed.startswith(f"Review: {self.old / 'docs' / 'a.docx'} → {self.new / 'docs' / 'a.docx'}\n"),
                        printed)

    def test_bytes_that_differ_without_a_prose_change(self) -> None:
        self.doc(self.old, "a.docx", "Same text.")
        make_docx(self.new / "a.docx", paragraph("Same text."), churn=True)
        self.assertNotEqual((self.old / "a.docx").read_bytes(), (self.new / "a.docx").read_bytes())
        single = self.out(Path("old", "a.docx"), Path("new", "a.docx"), code=0)
        self.assertEqual(self.out("old", "new", code=0),
                         f"Review: {shown('old', 'a.docx')} → {shown('new', 'a.docx')}\n" + self.body(single))

    def test_an_identical_move_is_one_renamed_line(self) -> None:
        self.doc(self.old, "old.docx", "Same text.")
        self.doc(self.new, "sub/new.docx", "Placeholder.")
        shutil.copyfile(self.old / "old.docx", self.new / "sub" / "new.docx")
        old, new = shown("old", "old.docx"), shown("new", "sub", "new.docx")
        self.assertEqual(self.out("old", "new", code=1), f"Renamed: {old} → {new} (identical file)\n")
        self.assertEqual(self.out("--format", "markdown", "old", "new", code=1),
                         f"## Renamed: `{old}` → `{new}` (identical file)\n")
        self.assertEqual(self.out("--no-renames", "old", "new", code=1), f"Removed: {old}\n\nAdded: {new}\n")

    def test_a_moved_and_edited_document_is_compared_as_a_likely_rename(self) -> None:
        self.doc(self.old, "a.docx", *CLAUSES)
        self.doc(self.new, "a v2.docx", *CLAUSES[:3], "This agreement is governed by the laws of Scotland.")
        old, new = shown("old", "a.docx"), shown("new", "a v2.docx")
        likely = LIKELY.format(3, 5)
        printed = self.out("old", "new", code=1)
        single = self.out(Path("old", "a.docx"), Path("new", "a v2.docx"), code=1)
        self.assertEqual(printed, f"Review: {old} → {new} ({likely})\n" + self.body(single))
        self.assertIn("+This agreement is governed by the laws of Scotland.", printed)
        printed = self.out("--format", "markdown", "old", "new", code=1)
        self.assertTrue(printed.startswith(f"## Review: `{old}` → `{new}` ({likely})\n\n"), printed)
        # In path order: "a v2.docx" sorts before "a.docx".
        self.assertEqual(self.out("--no-renames", "old", "new", code=1), f"Added: {new}\n\nRemoved: {old}\n")

    def test_an_unreadable_document_does_not_stop_the_others(self) -> None:
        self.doc(self.old, "a.docx", "Readable.")
        self.doc(self.old, "b.docx", "Before.")
        self.doc(self.new, "b.docx", "After.")
        (self.new / "a.docx").write_bytes(b"not a zip")
        self.doc(self.new, "c.docx", "Added.")
        result = self.pilcrow("review", "old", "new", code=2)
        printed = result.stdout.decode("utf-8")
        (line,) = result.stderr.decode("utf-8").splitlines()
        self.assertTrue(line.startswith(f"error: {shown('new', 'a.docx')}: cannot read DOCX"), line)
        # The report names it too, at its place in path order, with the same label and reason.
        single = self.out(Path("old", "b.docx"), Path("new", "b.docx"), code=1)
        self.assertEqual(printed, f"Could not be read: {line.removeprefix('error: ')}\n\n"
                                  f"Review: {shown('old', 'b.docx')} → {shown('new', 'b.docx')}\n" + self.body(single)
                         + f"\nAdded: {shown('new', 'c.docx')}\n")

    def test_an_entry_per_side_that_cannot_be_read(self) -> None:
        # The only changed document cannot be read on either side: the report still names both.
        (self.old / "sub").mkdir()
        (self.new / "sub").mkdir()
        (self.old / "sub" / "bad.docx").write_bytes(b"not a zip")
        (self.new / "sub" / "bad.docx").write_bytes(b"")
        result = self.pilcrow("review", "old", "new", code=2)
        lines = result.stderr.decode("utf-8").splitlines()
        self.assertEqual(len(lines), 2, lines)
        self.assertEqual(result.stdout.decode("utf-8"),
                         "".join(f"Could not be read: {line.removeprefix('error: ')}\n" for line in lines))
        old, new = shown("old", "sub", "bad.docx"), shown("new", "sub", "bad.docx")
        self.assertTrue(lines[0].startswith(f"error: {old}: cannot read DOCX: not a ZIP-based"), lines)
        self.assertTrue(lines[1].startswith(f"error: {new}: cannot read DOCX: the file is empty"), lines)
        md = self.pilcrow("review", "--format", "markdown", "old", "new", code=2)
        self.assertEqual(md.stderr, result.stderr)
        self.assertEqual(md.stdout.decode("utf-8"),
                         f"## Could not be read: `{old}`\n\ncannot read DOCX\\: not a ZIP-based DOCX package; "
                         "finish saving, check permissions, and retry\n\n"
                         f"## Could not be read: `{new}`\n\ncannot read DOCX\\: the file is empty; if it is still "
                         "being saved, finish saving and retry\n")

    def test_an_unreadable_candidate_stays_added_or_removed_with_a_note(self) -> None:
        self.doc(self.old, "a.docx", *CLAUSES)
        (self.new / "bad.docx").write_bytes(b"not a zip")
        result = self.pilcrow("review", "old", "new", code=1)
        self.assertEqual(result.stdout.decode("utf-8"),
                         f"Removed: {shown('old', 'a.docx')}\n\nAdded: {shown('new', 'bad.docx')}\n")
        (line,) = result.stderr.decode("utf-8").splitlines()
        self.assertTrue(line.startswith(f"note: {shown('new', 'bad.docx')}: not compared as a likely rename: "
                                        "cannot read DOCX"), line)

    def test_lock_files_and_excluded_folders_are_ignored(self) -> None:
        for folder in (self.old, self.new):
            self.doc(folder, "a.docx", "Same.")
        for name in ("~$a.docx", ".pilcrow/a.docx", ".git/a.docx", "sub/node_modules/x.docx"):
            (self.new / name).parent.mkdir(parents=True, exist_ok=True)
            (self.new / name).write_bytes(b"not a document")
        result = self.pilcrow("review", "old", "new", code=0)
        self.assertEqual(result.stdout.decode("utf-8"), NONE)
        self.assertEqual(result.stderr, b"")

    def test_symlinks_are_skipped_with_a_note_and_never_followed(self) -> None:
        self.doc(self.outside, "target.docx", "Outside the folders.")
        self.doc(self.outside, "folder/inner.docx", "Inside a linked folder.")
        self.doc(self.old, "a.docx", "Same.")
        shutil.copytree(self.old, self.new, dirs_exist_ok=True)
        self.link(self.new / "link.docx", self.outside / "target.docx")
        self.link(self.new / "linked", self.outside / "folder")
        self.link(self.old / "sub" / "gone.docx", self.outside / "missing.docx")  # a dangling link
        before = self.state()
        result = self.pilcrow("review", "old", "new", code=0)
        self.assertEqual(result.stdout.decode("utf-8"), NONE)
        self.assertEqual(result.stderr.decode("utf-8").replace("\r\n", "\n"), "".join(
            f"note: skipped {name}: symlinks are not followed\n"
            for name in (shown("old", "sub", "gone.docx"), shown("new", "link.docx"), shown("new", "linked"))))
        self.assertEqual(self.state(), before)

    def test_a_folder_inside_a_git_work_tree_is_read_from_disk(self) -> None:
        if shutil.which("git", path=os.environ.get("PATH")) is None:
            self.skipTest("git is not installed")
        git_env = {**os.environ, "GIT_CEILING_DIRECTORIES": str(self.base)}
        subprocess.run(["git", "init", "-q"], cwd=self.base, env=git_env, check=True, timeout=60)
        (self.base / ".gitignore").write_text("new/\n", encoding="utf-8")
        self.doc(self.old, "a.docx", "Old.")
        self.doc(self.new, "a.docx", "New.")
        printed = self.out("old", "new", code=1)
        self.assertTrue(printed.startswith(f"Review: {shown('old', 'a.docx')} → {shown('new', 'a.docx')}\n"), printed)

    def test_markdown_and_word_diff_match_the_two_file_form(self) -> None:
        self.doc(self.old, "docs/a.docx", "The supplier shall deliver the goods within 30 days.")
        self.doc(self.new, "docs/a.docx", "The supplier may deliver the goods within 60 days.")
        self.doc(self.new, "docs/c.docx", "A new document.")
        old, new, added = shown("old", "docs", "a.docx"), shown("new", "docs", "a.docx"), shown("new", "docs", "c.docx")
        for flags in (("--format", "markdown"), ("--word-diff",), ("--format", "markdown", "--word-diff")):
            with self.subTest(flags=flags):
                printed = self.out(*flags, "old", "new", code=1)
                single = self.out(*flags, Path("old", "docs", "a.docx"), Path("new", "docs", "a.docx"), code=1)
                markdown = "--format" in flags
                header = f"## Review: `{old}` → `{new}`" if markdown else f"Review: {old} → {new}"
                line = f"## Added: `{added}`" if markdown else f"Added: {added}"
                self.assertEqual(printed, f"{header}\n{self.body(single)}\n{line}\n")
                if "--word-diff" in flags:
                    self.assertIn("~ The supplier [-shall-]{+may+} deliver the goods within [-30-]{+60+} days.", printed)

    def test_argument_errors(self) -> None:
        self.doc(self.old, "a.docx", "Text.")
        (self.old / "inner").mkdir()
        cases = (
            (("old/a.docx", "new"), b"new is a folder but"),
            (("new", "old/a.docx"), b"new is a folder but"),
            (("old", "missing"), b"old is a folder but missing is not"),
            (("old", "old"), b"are the same folder"),
            (("old", "./old/"), b"are the same folder"),
            (("old", "old/inner"), b"is inside old"),
            (("old/inner", "old"), b"is inside old"),
            (("--rev", "HEAD", "old", "new"), b"drop --rev"),
            (("--conflict", "old", "new"), b"drop --conflict"),
            (("--all", "old", "new"), b"drop --all"),
            (("--merge-base", "old", "new"), b"drop --merge-base"),
            (("--root", "old", "old", "new"), b"drop --root"),
        )
        before = self.state()
        for args, message in cases:
            with self.subTest(args=args):
                result = self.pilcrow("review", *args, code=2)
                self.assertEqual(result.stdout, b"")
                self.assertIn(b"error: ", result.stderr)
                self.assertIn(message, result.stderr.replace(b"\\", b"/"))
        self.assertEqual(self.state(), before)


if __name__ == "__main__":
    unittest.main()
