"""`pilcrow review --rev REV [--rev REV2] --all`: every DOCX a branch or revision range changed.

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
    from .test_cli import PROJECT, R, W, make_docx, paragraph
    from .test_textconv import tree
except ImportError:  # discovered with -s tests: the directory itself is on sys.path
    from test_cli import PROJECT, R, W, make_docx, paragraph  # type: ignore[no-redef]
    from test_textconv import tree  # type: ignore[no-redef]

NONE = "No DOCX documents changed.\n"
LIKELY = "removed and added; compared as a likely rename: {} of {} distinct body lines shared"
# A stand-in for the parts a Word template supplies, which can dominate a package: Git's own rename
# detection may pair two documents built from one template, whatever their text.
STYLES = f'<w:styles xmlns:w="{W}">' + "".join(
    f'<w:style w:type="paragraph" w:styleId="Style{n}"><w:name w:val="Template style {n}"/>'
    '<w:rPr><w:rFonts w:ascii="Calibri"/><w:sz w:val="22"/></w:rPr></w:style>' for n in range(300)) + "</w:styles>"
STYLES_REL = f'<Relationship Id="styles" Type="{R}/styles" Target="styles.xml"/>'
CLAUSES = ("The supplier shall deliver the goods within thirty days of the order.",
           "Payment is due within fourteen days of the invoice date.",
           "Either party may end this agreement with ninety days' written notice.",
           "This agreement is governed by the laws of England and Wales.")


class ReviewAllTests(unittest.TestCase):
    def setUp(self) -> None:
        if shutil.which("git") is None:
            self.skipTest("git is not installed")
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-review-all-")
        self.addCleanup(self.temp.cleanup)
        base = Path(self.temp.name)
        self.repo = base / "repo"
        self.repo.mkdir()
        self.outside = base / "outside"  # not in any repository: GIT_CEILING_DIRECTORIES stops the search
        self.outside.mkdir()
        self.tmp = base / "tmp"  # an empty temporary directory for every process, to show nothing is written there
        self.tmp.mkdir()
        self.env = {**os.environ, "TMPDIR": str(self.tmp), "TEMP": str(self.tmp), "TMP": str(self.tmp),
                    "GIT_CEILING_DIRECTORIES": str(base)}
        self.env["PYTHONPATH"] = os.pathsep.join((str(PROJECT / "src"), self.env.get("PYTHONPATH", "")))
        # state() lists .git too, so stop the background maintenance and auto-gc that `git commit` can start.
        for args in (("init", "-q", "-b", "main"), ("config", "user.name", "Pilcrow Test"),
                     ("config", "user.email", "pilcrow@example.invalid"), ("config", "commit.gpgsign", "false"),
                     ("config", "maintenance.auto", "false"), ("config", "gc.auto", "0")):
            self.git(*args)

    def git(self, *args: str, cwd: Path | None = None) -> str:
        result = subprocess.run(["git", *args], cwd=cwd or self.repo, env=self.env, capture_output=True, timeout=60)
        self.assertEqual(result.returncode, 0, result.stderr)
        return result.stdout.decode("utf-8")

    def commit(self, message: str) -> None:
        self.git("add", "-A")
        self.git("commit", "-q", "--allow-empty", "-m", message)

    def doc(self, path: str, *sentences: str) -> None:
        target = self.repo / path
        target.parent.mkdir(parents=True, exist_ok=True)
        make_docx(target, "".join(paragraph(s) for s in sentences))

    def pilcrow(self, *args: str | Path, code: int, cwd: Path | None = None) -> subprocess.CompletedProcess[bytes]:
        result = subprocess.run([sys.executable, "-m", "pilcrow", *(str(arg) for arg in args)], cwd=cwd or self.repo,
                                env=self.env, capture_output=True, timeout=120)
        self.assertEqual(result.returncode, code, f"args={args!r}\nstdout={result.stdout!r}\nstderr={result.stderr!r}")
        self.assertNotIn(b"Traceback", result.stderr)
        return result

    def out(self, *args: str | Path, code: int, cwd: Path | None = None) -> str:
        result = self.pilcrow("review", *args, code=code, cwd=cwd)
        return result.stdout.decode("utf-8")

    def state(self) -> tuple[object, ...]:
        """The work tree (with .git), the index and the temporary directory, read without refreshing the index."""
        index = self.repo / ".git" / "index"
        status = subprocess.run(["git", "--no-optional-locks", "status", "--porcelain"], cwd=self.repo,
                                env=self.env, capture_output=True, timeout=60).stdout
        return tree(self.repo), index.stat().st_mtime_ns, status, tree(self.tmp)

    def branch(self) -> None:
        """main has a, b and d under docs/; feature edits a, adds c, removes d and leaves b alone."""
        self.doc("docs/a.docx", "The supplier shall deliver the goods within 30 days.", "Payment is due on receipt.")
        self.doc("docs/b.docx", "Unchanged.")
        self.doc("docs/d.docx", "To be removed.")
        self.commit("base")
        self.git("checkout", "-q", "-b", "feature")
        self.doc("docs/a.docx", "The supplier may deliver the goods within 60 days.", "Payment is due on receipt.")
        self.doc("docs/c.docx", "A new document.")
        (self.repo / "docs" / "d.docx").unlink()
        self.commit("feature")

    def body(self, report: str) -> str:
        """A report without its header line, which names the sides as each form spells them."""
        return report.split("\n", 1)[1]

    def test_a_branch_reports_changed_added_and_removed_documents_in_path_order(self) -> None:
        self.branch()
        before = self.state()
        printed = self.out("--rev", "main", "--all", code=1)
        self.assertEqual(self.state(), before)
        self.assertFalse((self.repo / ".pilcrow").exists())
        self.assertEqual(printed.count("Review: "), 1)
        self.assertNotIn("b.docx", printed)
        # a's report is the one the single-PATH form prints, after its header; c and d are one line each.
        single = self.out("--rev", "main", Path("docs", "a.docx"), code=1)
        self.assertEqual(printed, "Review: main:docs/a.docx → docs/a.docx\n" + self.body(single)
                         + "\nAdded: docs/c.docx\n\nRemoved: main:docs/d.docx\n")
        self.assertNotIn("/dev/null", printed)
        # Two revisions name both sides by revision; paths stay relative to the repository from a subfolder.
        printed = self.out("--rev", "main", "--rev", "feature", "--all", code=1, cwd=self.repo / "docs")
        self.assertTrue(printed.startswith("Review: main:docs/a.docx → feature:docs/a.docx\n\n"), printed)
        self.assertTrue(printed.endswith("\nAdded: feature:docs/c.docx\n\nRemoved: main:docs/d.docx\n"), printed)
        self.assertEqual(self.state(), before)

    def test_root_limits_the_scope(self) -> None:
        self.branch()
        self.doc("other.docx", "Outside the scope.")
        self.commit("other")
        self.assertIn("other.docx", self.out("--rev", "main", "--all", code=1))
        printed = self.out("--rev", "main", "--all", "--root", "docs", code=1)
        self.assertNotIn("other.docx", printed)
        self.assertIn("Review: main:docs/a.docx → docs/a.docx", printed)
        self.assertEqual(self.out("--rev", "feature", "--all", "--root", self.repo / "docs", code=0), NONE)
        result = self.pilcrow("review", "--rev", "main", "--all", "--root", "missing", code=2)
        self.assertIn(b"--root is not an existing directory", result.stderr)

    def test_a_pure_rename_is_one_renamed_line(self) -> None:
        self.doc("old.docx", "Same text.")
        self.commit("first")
        self.git("mv", "old.docx", "new.docx")
        before = self.state()
        # Against the work tree, the new file is hashed as Git would store it.
        self.assertEqual(self.out("--rev", "HEAD", "--all", code=1),
                         "Renamed: HEAD:old.docx → new.docx (identical file)\n")
        self.assertEqual(self.state(), before)
        self.commit("rename")
        self.assertEqual(self.out("--rev", "HEAD~1", "--rev", "HEAD", "--all", code=1),
                         "Renamed: HEAD~1:old.docx → HEAD:new.docx (identical file)\n")
        self.assertEqual(self.out("--rev", "HEAD~1", "--rev", "HEAD", "--all", "--format", "markdown", code=1),
                         "## Renamed: `HEAD~1:old.docx` → `HEAD:new.docx` (identical file)\n")
        # --no-renames lists both, as before.
        self.assertEqual(self.out("--rev", "HEAD~1", "--rev", "HEAD", "--all", "--no-renames", code=1),
                         "Added: HEAD:new.docx\n\nRemoved: HEAD~1:old.docx\n")

    def blob_file(self, spec: str, name: str) -> Path:
        """The blob ``spec`` (REV:PATH) written to a file outside the repository, to review on its own."""
        target = self.outside / name
        target.write_bytes(subprocess.run(["git", "show", spec], cwd=self.repo, env=self.env, capture_output=True,
                                          check=True, timeout=60).stdout)
        return target

    def test_a_rename_with_an_edit_is_compared_as_a_likely_rename(self) -> None:
        self.doc("a.docx", *CLAUSES)
        self.commit("first")
        self.git("mv", "a.docx", "a v2.docx")
        self.doc("a v2.docx", *CLAUSES[:3], "This agreement is governed by the laws of Scotland.")
        likely = LIKELY.format(3, 5)
        # Against the work tree: staged with git mv, or only moved on disk (deleted and untracked).
        printed = self.out("--rev", "HEAD", "--all", code=1)
        self.assertTrue(printed.startswith(f"Review: HEAD:a.docx → a v2.docx ({likely})\n\n"), printed)
        self.assertIn("-This agreement is governed by the laws of England and Wales.", printed)
        self.assertIn("+This agreement is governed by the laws of Scotland.", printed)
        self.git("reset", "-q")
        self.assertEqual(self.out("--rev", "HEAD", "--all", code=1), printed)
        self.commit("rename and edit")
        printed = self.out("--rev", "HEAD~1", "--rev", "HEAD", "--all", code=1)
        # The report is the one reviewing the two files directly prints, after its header.
        single = self.out(self.blob_file("HEAD~1:a.docx", "old.docx"), self.blob_file("HEAD:a v2.docx", "new.docx"),
                          code=1)
        self.assertEqual(printed, f"Review: HEAD~1:a.docx → HEAD:a v2.docx ({likely})\n" + self.body(single))
        self.assertNotIn("Renamed", printed)
        self.assertEqual(self.out("--rev", "HEAD~1", "--rev", "HEAD", "--all", code=1), printed)  # repeatable
        printed = self.out("--rev", "HEAD~1", "--rev", "HEAD", "--all", "--format", "markdown", code=1)
        self.assertTrue(printed.startswith(f"## Review: `HEAD~1:a.docx` → `HEAD:a v2.docx` ({likely})\n\n"),
                        printed)
        self.assertIn("+This agreement is governed by the laws of Scotland.", printed)
        self.assertEqual(self.out("--rev", "HEAD~1..HEAD", "--all", "--no-renames", code=1),
                         "Added: HEAD:a v2.docx\n\nRemoved: HEAD~1:a.docx\n")

    def test_a_pair_under_a_root_or_from_a_merge_base_is_named_by_its_repository_path(self) -> None:
        self.doc("sub/a.docx", *CLAUSES)
        self.commit("first")
        self.git("checkout", "-q", "-b", "feature")
        self.git("mv", "sub/a.docx", "sub/b.docx")
        self.doc("sub/b.docx", *CLAUSES[1:], "A new last clause.")
        self.commit("rename and edit")
        self.git("checkout", "-q", "main")
        self.doc("sub/other.docx", "Added on main since the fork.")
        self.commit("main moves on")
        fork = self.git("rev-parse", "--short", "main~1").strip()
        for args in (("--rev", "main...feature"), ("--rev", "main", "--rev", "feature", "--merge-base")):
            with self.subTest(args=args):
                printed = self.out(*args, "--all", "--root", "sub", code=1)
                self.assertTrue(printed.startswith(
                    f"Review: {fork}:sub/a.docx → feature:sub/b.docx ({LIKELY.format(3, 5)})\n\n"), printed)
                self.assertNotIn("other.docx", printed)
        # From inside the folder, against the work tree, with a rename made only on disk.
        self.git("checkout", "-q", "feature")
        os.replace(self.repo / "sub" / "b.docx", self.repo / "sub" / "c.docx")
        self.assertEqual(self.out("--rev", "HEAD", "--all", code=1, cwd=self.repo / "sub"),
                         "Renamed: HEAD:sub/b.docx → sub/c.docx (identical file)\n")

    def test_a_pair_prints_at_its_new_path(self) -> None:
        self.doc("c.docx", "To be removed.")
        self.doc("m.docx", "Before.")
        self.doc("z.docx", *CLAUSES)
        self.commit("first")
        (self.repo / "c.docx").unlink()
        (self.repo / "z.docx").unlink()
        self.doc("a.docx", "Brand new.")
        self.doc("b.docx", *CLAUSES[1:], "A new last clause.")
        self.doc("m.docx", "After.")
        self.commit("second")
        printed = self.out("--rev", "HEAD~1", "--rev", "HEAD", "--all", code=1)
        headers = [line for line in printed.splitlines() if line.startswith(("Review: ", "Added: ", "Removed: "))]
        self.assertEqual(headers, ["Added: HEAD:a.docx",
                                   f"Review: HEAD~1:z.docx → HEAD:b.docx ({LIKELY.format(3, 5)})",
                                   "Removed: HEAD~1:c.docx",
                                   "Review: HEAD~1:m.docx → HEAD:m.docx"])
        self.assertEqual(self.out("--rev", "HEAD~1", "--rev", "HEAD", "--all", code=1), printed)

    def test_documents_that_only_look_alike_stay_removed_and_added(self) -> None:
        cases = {
            # Two documents from one template, sharing only their title line.
            "same template": (lambda path: make_docx(self.repo / path, paragraph("Agreement") + "".join(
                paragraph(c) for c in CLAUSES), extra={"word/styles.xml": STYLES}, relationships=STYLES_REL),
                lambda path: make_docx(self.repo / path, paragraph("Agreement") + "".join(paragraph(c) for c in (
                    "The tenant shall pay rent monthly in advance.", "The landlord shall keep the roof in repair.",
                    "Pets are not allowed without written consent.")), extra={"word/styles.xml": STYLES},
                    relationships=STYLES_REL)),
            # Forty paragraphs replaced by two of them.
            "forty to two": (lambda path: self.doc(path, *(f"Paragraph {n} of the long report." for n in range(40))),
                             lambda path: self.doc(path, "Paragraph 3 of the long report.",
                                                   "Paragraph 17 of the long report.")),
            # The same header and footer around different bodies: counted, they would make the pair.
            "headers and footers": (lambda path: self.framed(path, "Dear Sam."),
                                    lambda path: self.framed(path, "Dear Kim.")),
        }
        for name, (old, new) in cases.items():
            with self.subTest(name):
                self.git("rm", "-q", "-r", "--ignore-unmatch", ".")
                old("old.docx")
                self.commit(f"{name}: old")
                (self.repo / "old.docx").unlink()
                new("new.docx")
                self.commit(f"{name}: new")
                self.assertEqual(self.out("--rev", "HEAD~1", "--rev", "HEAD", "--all", code=1),
                                 "Added: HEAD:new.docx\n\nRemoved: HEAD~1:old.docx\n")

    def framed(self, path: str, *sentences: str) -> None:
        """A document with a two-line header and a one-line footer around ``sentences``."""
        header = f'<w:hdr xmlns:w="{W}">{paragraph("Northwind Trading Company Limited")}{paragraph("12 Harbour Road, Portsmouth")}</w:hdr>'
        footer = f'<w:ftr xmlns:w="{W}">{paragraph("Confidential: for the named recipient only")}</w:ftr>'
        relationships = (f'<Relationship Id="h" Type="{R}/header" Target="header1.xml"/>'
                         f'<Relationship Id="f" Type="{R}/footer" Target="footer1.xml"/>')
        body = "".join(paragraph(s) for s in sentences) + (
            '<w:sectPr><w:headerReference w:type="default" r:id="h"/>'
            '<w:footerReference w:type="default" r:id="f"/></w:sectPr>')
        make_docx(self.repo / path, body, extra={"word/header1.xml": header, "word/footer1.xml": footer},
                  relationships=relationships)

    def test_ambiguous_candidates_pair_nothing(self) -> None:
        self.doc("old.docx", *CLAUSES)
        self.commit("first")
        (self.repo / "old.docx").unlink()
        # Two near-equal edits: neither beats the other by the margin.
        self.doc("one.docx", *CLAUSES[:3], "This agreement is governed by Irish law.")
        self.doc("two.docx", *CLAUSES[:3], "This agreement is governed by Dutch law.")
        self.commit("two edits")
        self.assertEqual(self.out("--rev", "HEAD~1", "--rev", "HEAD", "--all", code=1),
                         "Removed: HEAD~1:old.docx\n\nAdded: HEAD:one.docx\n\nAdded: HEAD:two.docx\n")
        # Two identical copies of the removed document: a copy, not a rename.
        self.git("rm", "-q", "one.docx", "two.docx")
        self.git("checkout", "HEAD~1", "--", "old.docx")
        self.commit("restore")
        shutil.copyfile(self.repo / "old.docx", self.repo / "copy 1.docx")
        shutil.copyfile(self.repo / "old.docx", self.repo / "copy 2.docx")
        (self.repo / "old.docx").unlink()
        self.commit("copies")
        self.assertEqual(self.out("--rev", "HEAD~1", "--rev", "HEAD", "--all", code=1),
                         "Added: HEAD:copy 1.docx\n\nAdded: HEAD:copy 2.docx\n\nRemoved: HEAD~1:old.docx\n")

    def test_more_than_fifty_candidates_are_not_compared(self) -> None:
        for n in range(51):
            self.doc(f"docs/{n:02}.docx", f"Only in document {n}.", f"Nothing else in {n}.")
        self.doc("a.docx", *CLAUSES)
        self.commit("first")
        shutil.rmtree(self.repo / "docs")
        self.git("mv", "a.docx", "b.docx")
        self.doc("b.docx", *CLAUSES[1:], "A new last clause.")
        self.commit("second")
        printed = self.out("--rev", "HEAD~1", "--rev", "HEAD", "--all", code=1)
        self.assertEqual(printed, self.out("--rev", "HEAD~1", "--rev", "HEAD", "--all", "--no-renames", code=1))
        self.assertTrue(printed.startswith("Removed: HEAD~1:a.docx\n\nAdded: HEAD:b.docx\n\n"), printed)
        # With fifty, they are.
        self.git("checkout", "-q", "HEAD~1", "--", "docs/49.docx", "docs/50.docx")
        self.commit("fifty")
        printed = self.out("--rev", "HEAD~2", "--rev", "HEAD", "--all", code=1)
        self.assertTrue(printed.startswith(f"Review: HEAD~2:a.docx → HEAD:b.docx ({LIKELY.format(3, 5)})\n"),
                        printed)

    def test_an_unreadable_candidate_stays_added_or_removed_with_a_note(self) -> None:
        self.doc("a.docx", *CLAUSES)
        self.commit("first")

        def note(result: subprocess.CompletedProcess[bytes], label: str) -> None:
            (line,) = result.stderr.decode("utf-8").splitlines()
            self.assertTrue(line.startswith(f"note: {label}: not compared as a likely rename: cannot read DOCX"), line)

        # An unreadable work-tree file on the added side.
        (self.repo / "a.docx").unlink()
        (self.repo / "bad.docx").write_bytes(b"not a zip")
        result = self.pilcrow("review", "--rev", "HEAD", "--all", code=1)
        self.assertEqual(result.stdout.decode("utf-8"), "Removed: HEAD:a.docx\n\nAdded: bad.docx\n")
        note(result, "bad.docx")
        # A committed one on the added side,
        self.commit("second")
        result = self.pilcrow("review", "--rev", "HEAD~1", "--rev", "HEAD", "--all", code=1)
        self.assertEqual(result.stdout.decode("utf-8"), "Removed: HEAD~1:a.docx\n\nAdded: HEAD:bad.docx\n")
        note(result, "HEAD:bad.docx")
        # and on the removed side.
        (self.repo / "bad.docx").unlink()
        self.doc("good.docx", *CLAUSES)
        result = self.pilcrow("review", "--rev", "HEAD", "--all", code=1)
        self.assertEqual(result.stdout.decode("utf-8"), "Removed: HEAD:bad.docx\n\nAdded: good.docx\n")
        note(result, "HEAD:bad.docx")

    def test_a_symlink_beside_a_removed_document_is_never_read(self) -> None:
        self.doc("a.docx", *CLAUSES)
        self.commit("first")
        (self.outside / "target.docx").write_bytes((self.repo / "a.docx").read_bytes())
        (self.repo / "a.docx").unlink()
        self.link("b.docx", str(self.outside / "target.docx"))
        result = self.pilcrow("review", "--rev", "HEAD", "--all", code=1)
        self.assertEqual(result.stdout.decode("utf-8"), "Removed: HEAD:a.docx\n")
        self.notes(result, "b.docx")

    def test_no_renames_needs_rev_and_all(self) -> None:
        self.doc("a.docx", "Text.")
        self.commit("first")
        for args in (("--no-renames", "--rev", "HEAD", "a.docx"), ("--no-renames", "a.docx", "a.docx"),
                     ("--no-renames", "--conflict", "a.docx"), ("--no-renames", "--conflict", "--all")):
            with self.subTest(args=args):
                result = self.pilcrow("review", *args, code=2)
                self.assertEqual(result.stdout, b"")
                self.assertIn(b"--no-renames", result.stderr)
        self.assertIn(b"--no-renames", self.pilcrow("review", "--help", code=0).stdout)

    def test_one_revision_reads_the_work_tree(self) -> None:
        self.doc("a.docx", "Committed.")
        self.doc("b.docx", "Untouched.")
        (self.repo / ".gitignore").write_text("ignored.docx\n", encoding="utf-8")
        self.commit("first")
        self.doc("a.docx", "Uncommitted edit.")
        self.doc("new.docx", "Untracked.")
        self.doc("ignored.docx", "Ignored.")
        self.doc("~$a.docx", "A Word lock file.")
        self.doc(".pilcrow/companion.docx", "Under the output folder.")
        before = self.state()
        printed = self.out("--rev", "HEAD", "--all", code=1)
        self.assertEqual(self.state(), before)
        self.assertTrue(printed.startswith("Review: HEAD:a.docx → a.docx\n\n"), printed)
        self.assertIn("+Uncommitted edit.", printed)
        self.assertTrue(printed.endswith("\nAdded: new.docx\n"), printed)
        for name in ("b.docx", "ignored", "~$", ".pilcrow"):
            self.assertNotIn(name, printed)
        # A document removed from the index but still on disk exists on both sides.
        self.git("rm", "-q", "--cached", "b.docx")
        printed = self.out("--rev", "HEAD", "--all", code=1)
        self.assertIn("Review: HEAD:b.docx → b.docx\n\nProse: no changes\n", printed)
        self.assertNotIn("Added: b.docx", printed)
        # Two revisions never read the work tree.
        self.assertEqual(self.out("--rev", "HEAD", "--rev", "HEAD", "--all", code=0), NONE)

    def test_two_revisions_ignore_the_work_tree(self) -> None:
        self.branch()
        self.doc("docs/a.docx", "An uncommitted edit.")
        printed = self.out("--rev", "main", "--rev", "feature", "--all", code=1)
        self.assertIn("+The supplier may deliver", printed)
        self.assertNotIn("uncommitted", printed)

    def test_merge_base_leaves_out_edits_made_on_the_other_branch(self) -> None:
        self.branch()
        fork = self.git("merge-base", "main", "feature").strip()
        short = self.git("rev-parse", "--short", fork).strip()
        self.git("checkout", "-q", "main")
        self.doc("docs/b.docx", "Edited on main.")
        self.commit("main edit")
        self.git("checkout", "-q", "feature")
        before = self.state()
        direct = self.out("--rev", "main", "--all", code=1)
        self.assertIn("Review: main:docs/b.docx → docs/b.docx", direct)
        for args in (("--rev", "main"), ("--rev", "main", "--rev", "feature")):
            with self.subTest(args=args):
                printed = self.out(*args, "--all", "--merge-base", code=1)
                self.assertNotIn("b.docx", printed)
                self.assertTrue(printed.startswith(f"Review: {short}:docs/a.docx → "), printed)
                self.assertTrue(printed.endswith(f"\nRemoved: {short}:docs/d.docx\n"), printed)
        self.assertEqual(self.state(), before)
        # Unrelated histories have no merge base.
        self.git("checkout", "-q", "--orphan", "lonely")
        self.commit("unrelated")
        result = self.pilcrow("review", "--rev", "main", "--all", "--merge-base", code=2)
        self.assertEqual(result.stdout, b"")
        self.assertIn(b"error: main and HEAD have no common ancestor", result.stderr)

    def test_an_unreadable_document_does_not_stop_the_others(self) -> None:
        self.doc("a.docx", "First.")
        self.doc("b.docx", "Before.")
        self.commit("first")
        (self.repo / "a.docx").write_bytes(b"not a zip")
        self.doc("b.docx", "After.")
        self.commit("second")
        before = self.state()
        result = self.pilcrow("review", "--rev", "HEAD~1", "--rev", "HEAD", "--all", code=2)
        self.assertEqual(self.state(), before)
        self.assertIn(b"error: HEAD:a.docx: cannot read DOCX", result.stderr)
        self.assertTrue(result.stdout.startswith(b"Review: HEAD~1:b.docx \xe2\x86\x92 HEAD:b.docx\n"), result.stdout)
        self.assertIn(b"+After.", result.stdout)
        self.assertNotIn(b"a.docx", result.stdout)
        # The work-tree side of a document is read from the file.
        result = self.pilcrow("review", "--rev", "HEAD~1", "--all", code=2)
        self.assertIn(b"error: a.docx: cannot read DOCX", result.stderr)

    def link(self, path: str, target: str) -> None:
        source = self.repo / path
        source.parent.mkdir(parents=True, exist_ok=True)
        if source.is_symlink() or source.exists():
            source.unlink()
        try:
            source.symlink_to(Path(target))  # native separators: Windows cannot follow a target spelled with "/"
        except OSError as exc:  # Windows without the symlink privilege
            self.skipTest(f"cannot create a symlink: {exc}")
        self.git("config", "core.symlinks", "true")  # Git for Windows may default to storing links as files

    def notes(self, result: subprocess.CompletedProcess[bytes], *names: str) -> None:
        self.assertEqual(result.stderr.decode("utf-8").replace("\r\n", "\n"),
                         "".join(f"note: skipped {name}: symlinks are not followed\n" for name in names))

    def test_a_symlink_on_both_sides_is_not_listed(self) -> None:
        self.doc("a.docx", "First.")
        self.doc("b.docx", "Second.")
        self.commit("documents")
        self.link("docs/link.docx", "../a.docx")
        for name in ("one.txt", "two.txt"):
            (self.outside / name).write_text("Not a document.", encoding="utf-8")
        self.link("out.docx", "../outside/one.txt")  # a link's target path is never read as a document
        self.commit("links added")
        self.link("docs/link.docx", "../b.docx")
        self.link("out.docx", "../outside/two.txt")
        self.commit("links retargeted")
        before = self.state()
        result = self.pilcrow("review", "--rev", "HEAD~1", "--rev", "HEAD", "--all", code=0)
        self.assertEqual(result.stdout.decode("utf-8"), NONE)
        self.notes(result, "docs/link.docx", "out.docx")
        # Added or removed as links, they are not documents either.
        result = self.pilcrow("review", "--rev", "HEAD~2", "--rev", "HEAD~1", "--all", code=0)
        self.assertEqual(result.stdout.decode("utf-8"), NONE)
        self.notes(result, "docs/link.docx", "out.docx")
        result = self.pilcrow("review", "--rev", "HEAD~1..HEAD~2", "--all", code=0)
        self.assertEqual(result.stdout.decode("utf-8"), NONE)
        # From a subfolder, notes name the path in the repository, as the listing does.
        result = self.pilcrow("review", "--rev", "HEAD~1", "--rev", "HEAD", "--all", code=0, cwd=self.repo / "docs")
        self.notes(result, "docs/link.docx")
        self.assertEqual(self.state(), before)

    def test_a_file_replaced_by_a_symlink_is_removed_and_the_reverse_added(self) -> None:
        self.doc("a.docx", "First.")
        self.doc("b.docx", "Becomes a link.")
        self.link("c.docx", "a.docx")
        self.commit("first")
        self.link("b.docx", "a.docx")
        (self.repo / "c.docx").unlink()
        self.doc("c.docx", "Was a link.")
        self.commit("swapped")
        before = self.state()
        result = self.pilcrow("review", "--rev", "HEAD~1", "--rev", "HEAD", "--all", code=1)
        self.assertEqual(result.stdout.decode("utf-8"), "Removed: HEAD~1:b.docx\n\nAdded: HEAD:c.docx\n")
        self.notes(result, "b.docx", "c.docx")
        result = self.pilcrow("review", "--rev", "HEAD", "--rev", "HEAD~1", "--all", code=1)
        self.assertEqual(result.stdout.decode("utf-8"), "Added: HEAD~1:b.docx\n\nRemoved: HEAD:c.docx\n")
        self.notes(result, "b.docx", "c.docx")
        self.assertEqual(self.state(), before)

    def test_symlinks_in_the_work_tree_are_not_documents(self) -> None:
        self.doc("a.docx", "First.")
        self.doc("b.docx", "Becomes a link.")
        self.doc("d.docx", "Removed from the index, then a link.")
        self.link("c.docx", "a.docx")
        self.link("e.docx", "a.docx")
        self.commit("first")
        self.link("b.docx", "a.docx")  # tracked file now a link, not staged
        (self.repo / "c.docx").unlink()
        self.doc("c.docx", "Was a link.")  # tracked link now a file, not staged
        self.link("e.docx", "b.docx")  # tracked link retargeted
        self.git("rm", "-q", "--cached", "d.docx")
        self.link("d.docx", "a.docx")  # untracked link where a document was
        self.link("sub/new.docx", "../a.docx")  # untracked link
        before = self.state()
        result = self.pilcrow("review", "--rev", "HEAD", "--all", code=1)
        self.assertEqual(result.stdout.decode("utf-8"),
                         "Removed: HEAD:b.docx\n\nAdded: c.docx\n\nRemoved: HEAD:d.docx\n")
        self.notes(result, "b.docx", "c.docx", "d.docx", "e.docx", "sub/new.docx")
        self.assertEqual(self.state(), before)
        # A link removed from the index with a document now on disk: the document is added.
        self.git("rm", "-q", "--cached", "e.docx")
        (self.repo / "e.docx").unlink()
        self.doc("e.docx", "Now a document.")
        result = self.pilcrow("review", "--rev", "HEAD", "--all", code=1)
        self.assertIn("\nAdded: e.docx\n", result.stdout.decode("utf-8"))

    def test_no_changed_documents(self) -> None:
        self.doc("a.docx", "Text.")
        self.commit("first")
        (self.repo / "notes.txt").write_text("not a document\n", encoding="utf-8")
        self.commit("second")
        self.assertEqual(self.out("--rev", "HEAD", "--all", code=0), NONE)
        self.assertEqual(self.out("--rev", "HEAD~1", "--rev", "HEAD", "--all", code=0), NONE)
        self.assertEqual(self.out("--rev", "HEAD~1", "--all", "--format", "markdown", code=0), NONE)

    def test_markdown_and_word_diff_match_the_single_document_form(self) -> None:
        self.branch()
        for flags in (("--format", "markdown"), ("--word-diff",), ("--format", "markdown", "--word-diff")):
            with self.subTest(flags=flags):
                printed = self.out(*flags, "--rev", "main", "--rev", "feature", "--all", code=1)
                single = self.out(*flags, "--rev", "main", "--rev", "feature", Path("docs", "a.docx"), code=1)
                markdown = "--format" in flags
                header = ("## Review: `main:docs/a.docx` → `feature:docs/a.docx`" if markdown
                          else "Review: main:docs/a.docx → feature:docs/a.docx")
                added, removed = (("## Added: `feature:docs/c.docx`", "## Removed: `main:docs/d.docx`") if markdown
                                  else ("Added: feature:docs/c.docx", "Removed: main:docs/d.docx"))
                self.assertEqual(printed, f"{header}\n{self.body(single)}\n{added}\n\n{removed}\n")
                if "--word-diff" in flags:
                    self.assertIn("~ The supplier [-shall-]{+may+} deliver the goods within [-30-]{+60+} days.", printed)

    def test_markdown_escapes_document_text(self) -> None:
        self.doc("a.docx", "Plain.")
        self.commit("first")
        self.doc("a.docx", "``` # <b>bold</b> [link](https://x.example)")
        self.commit("second")
        printed = self.out("--format", "markdown", "--rev", "HEAD~1", "--rev", "HEAD", "--all", code=1)
        self.assertEqual(printed, self.out("--format", "markdown", "--rev", "HEAD~1", "--rev", "HEAD", "a.docx", code=1))
        self.assertIn("````diff", printed)  # the fence outruns the backticks in the document

    def test_a_nested_repository_does_not_hide_a_listed_document(self) -> None:
        self.doc("sub/a.docx", "Before.")
        self.commit("first")
        self.doc("sub/a.docx", "After.")
        self.commit("second")
        self.git("init", "-q", cwd=self.repo / "sub")  # a repository appears on the path later
        for args in (("--rev", "HEAD~1", "--rev", "HEAD"), ("--rev", "HEAD~1")):
            with self.subTest(args=args):
                result = self.pilcrow("review", *args, "--all", code=1)
                self.assertEqual(result.stderr, b"")
                self.assertIn(b"+After.", result.stdout)

    def test_usage_errors(self) -> None:
        self.branch()
        before = self.state()
        cases = [
            (("--rev", "main", "--all", "docs/a.docx"), b"--all reviews every changed DOCX; give no PATH"),
            (("--all",), b"--all needs --rev REV"),
            (("--merge-base", "--rev", "main", "docs/a.docx"), b"--merge-base needs --all"),
            (("--root", "docs", "--rev", "main", "docs/a.docx"), b"--root needs --all"),
            (("--rev", "main", "--rev", "main", "--rev", "main", "--all"), b"give --rev at most twice"),
        ]
        for args, message in cases:
            with self.subTest(args=args):
                result = self.pilcrow("review", *args, code=2)
                self.assertEqual(result.stdout, b"")
                self.assertIn(message, result.stderr)
                self.assertIn(b"usage:", result.stderr)
        self.assertEqual(self.state(), before)

    def test_revision_errors(self) -> None:
        self.branch()
        cases: list[tuple[tuple[str, ...], Path, bytes]] = [
            (("--rev", "no-such-revision", "--all"), self.repo, b"error: unknown revision 'no-such-revision'"),
            (("--rev", "main", "--rev", "nope", "--all"), self.repo, b"error: unknown revision 'nope'"),
            (("--rev=-c", "--all"), self.repo, b'error: -c: a revision must not start with "-"'),
            (("--rev", "main", "--all"), self.outside, b"error: not a git repository"),
        ]
        for args, cwd, message in cases:
            with self.subTest(args=args):
                result = self.pilcrow("review", *args, cwd=cwd, code=2)
                self.assertEqual(result.stdout, b"")
                self.assertIn(message, result.stderr)

    def moved(self) -> None:
        """branch(), then main moves on with its own edit to b, and feature is checked out again."""
        self.branch()
        self.git("checkout", "-q", "main")
        self.doc("docs/b.docx", "Edited on main.")
        self.commit("main edit")
        self.git("checkout", "-q", "feature")

    def test_a_two_dot_range_is_two_revisions(self) -> None:
        self.moved()
        before = self.state()
        for flags in ((), ("--format", "markdown"), ("--word-diff",), ("--format", "markdown", "--word-diff")):
            with self.subTest(flags=flags):
                expected = self.pilcrow("review", *flags, "--rev", "main", "--rev", "feature", "--all", code=1)
                printed = self.pilcrow("review", *flags, "--rev", "main..feature", "--all", code=1)
                self.assertEqual(printed.stdout, expected.stdout)
                self.assertEqual(printed.stderr, b"")
        # main's own edit to b shows, reversed, as git diff main..feature does.
        printed = self.out("--rev", "main..feature", "--all", code=1)
        self.assertIn("Review: main:docs/b.docx → feature:docs/b.docx", printed)
        self.assertIn("-Edited on main.", printed)
        self.assertEqual(self.out("--rev", "feature..feature", "--all", code=0), NONE)
        self.assertEqual(self.state(), before)

    def test_a_three_dot_range_compares_from_the_merge_base(self) -> None:
        self.moved()
        short = self.git("rev-parse", "--short", self.git("merge-base", "main", "feature").strip()).strip()
        before = self.state()
        for flags in ((), ("--format", "markdown"), ("--word-diff",), ("--format", "markdown", "--word-diff")):
            with self.subTest(flags=flags):
                expected = self.pilcrow("review", *flags, "--rev", "main", "--rev", "feature", "--all",
                                        "--merge-base", code=1)
                printed = self.pilcrow("review", *flags, "--rev", "main...feature", "--all", code=1)
                self.assertEqual(printed.stdout, expected.stdout)
                # A two-dot range with --merge-base is the same as three dots, as with two --revs.
                self.assertEqual(self.pilcrow("review", *flags, "--rev", "main..feature", "--merge-base", "--all",
                                              code=1).stdout, expected.stdout)
        printed = self.out("--rev", "main...feature", "--all", code=1)
        self.assertNotIn("b.docx", printed)  # edited only on main
        self.assertTrue(printed.startswith(f"Review: {short}:docs/a.docx → feature:docs/a.docx\n"), printed)
        self.assertTrue(printed.endswith(f"\nAdded: feature:docs/c.docx\n\nRemoved: {short}:docs/d.docx\n"), printed)
        # From main's side, only main's edit shows.
        printed = self.out("--rev", "feature...main", "--all", code=1)
        self.assertEqual(printed.count("Review: "), 1)
        self.assertIn(f"Review: {short}:docs/b.docx → main:docs/b.docx", printed)
        self.assertNotIn("a.docx", printed)
        self.assertEqual(self.state(), before)

    def test_an_empty_side_of_a_range_is_head(self) -> None:
        self.moved()
        self.doc("docs/a.docx", "An uncommitted edit.")  # a range never reads the work tree
        before = self.state()
        cases = [
            ("main..", ("--rev", "main", "--rev", "HEAD")),
            ("..main", ("--rev", "HEAD", "--rev", "main")),
            ("main...", ("--rev", "main", "--rev", "HEAD", "--merge-base")),
            ("...main", ("--rev", "HEAD", "--rev", "main", "--merge-base")),
        ]
        for spelling, expanded in cases:
            with self.subTest(spelling=spelling):
                printed = self.out("--rev", spelling, "--all", code=1)
                self.assertEqual(printed, self.out(*expanded, "--all", code=1))
                self.assertNotIn("uncommitted", printed)
        self.assertIn("Review: main:docs/a.docx → HEAD:docs/a.docx", self.out("--rev", "main..", "--all", code=1))
        self.assertEqual(self.state(), before)

    def test_range_usage_errors(self) -> None:
        self.branch()
        before = self.state()
        cases = [
            (("--rev", "..", "--all"), b"the range '..' names no revision"),
            (("--rev", "...", "--all"), b"the range '...' names no revision"),
            (("--rev", "...", "docs/a.docx"), b"the range '...' names no revision"),
            (("--rev", "main..feature", "--rev", "main", "--all"), b"a range already names both sides"),
            (("--rev", "main", "--rev", "main..feature", "--all"), b"a range already names both sides"),
            (("--rev", "main", "--rev", "main...feature", "docs/a.docx"), b"a range already names both sides"),
            (("--rev", "main...feature", "--merge-base", "--all"), b"main...feature already compares from the merge base"),
            (("--rev", "main..feature", "--merge-base", "docs/a.docx"), b"--merge-base needs --all"),
            (("--rev", "main..feature", "--all", "docs/a.docx"), b"--all reviews every changed DOCX; give no PATH"),
        ]
        for args, message in cases:
            with self.subTest(args=args):
                result = self.pilcrow("review", *args, code=2)
                self.assertEqual(result.stdout, b"")
                self.assertIn(message, result.stderr)
                self.assertIn(b"usage:", result.stderr)
        self.assertEqual(self.state(), before)

    def test_range_revision_errors_name_the_side(self) -> None:
        self.branch()
        self.git("checkout", "-q", "--orphan", "lonely")
        self.commit("unrelated")
        self.git("checkout", "-q", "feature")
        before = self.state()
        cases: list[tuple[tuple[str, ...], Path, bytes]] = [
            (("--rev", "nope..feature"), self.repo, b"error: unknown revision 'nope' (in 'nope..feature')\n"),
            (("--rev", "main...nope"), self.repo, b"error: unknown revision 'nope' (in 'main...nope')\n"),
            (("--rev=-c..main",), self.repo, b'error: -c: a revision must not start with "-" (in \'-c..main\')\n'),
            (("--rev", "main..-c"), self.repo, b'error: -c: a revision must not start with "-" (in \'main..-c\')\n'),
            (("--rev", "main...lonely"), self.repo,
             b"error: main and lonely have no common ancestor (in 'main...lonely')\n"),
            (("--rev", "main..feature"), self.outside, b"error: not a git repository"),
        ]
        for args, cwd, message in cases:
            with self.subTest(args=args):
                result = self.pilcrow("review", *args, "--all", cwd=cwd, code=2)
                self.assertEqual(result.stdout, b"")
                stderr = result.stderr.replace(b"\r\n", b"\n")  # stderr is a text stream: CRLF on Windows
                self.assertTrue(stderr.startswith(message), stderr)
        self.assertEqual(self.state(), before)

    def conflicted_merge(self) -> None:
        """A merge stopped with a.docx and "docs/b c.docx" conflicted; main alone changed c.docx."""
        (self.repo / ".gitattributes").write_text("*.[dD][oO][cC][xX] -merge\n", encoding="utf-8")
        for path in ("a.docx", "docs/b c.docx"):
            self.doc(path, "The supplier shall deliver the goods within 30 days.")
        self.doc("c.docx", "Unchanged on feature.")
        self.commit("base")
        self.git("checkout", "-q", "-b", "feature")
        for path in ("a.docx", "docs/b c.docx"):
            self.doc(path, "The supplier may deliver the goods within 30 days.")
        self.commit("feature")
        self.git("checkout", "-q", "main")
        for path in ("a.docx", "docs/b c.docx"):
            self.doc(path, "The supplier shall deliver the goods within 60 days.")
        self.doc("c.docx", "Edited on main.")
        self.commit("main")
        result = subprocess.run(["git", "merge", "-q", "feature"], cwd=self.repo, env=self.env, capture_output=True,
                                timeout=60)
        self.assertEqual(result.returncode, 1, result.stderr)
        self.assertEqual(sorted({line.split("\t", 1)[1] for line in self.git("ls-files", "-u").splitlines()}),
                         ["a.docx", "docs/b c.docx"])

    def test_a_conflicted_document_against_the_work_tree_is_listed_not_compared(self) -> None:
        self.conflicted_merge()
        hint = "(review it with pilcrow review --conflict --all)"
        expected = f"Conflicted: a.docx {hint}\n\nConflicted: docs/b c.docx {hint}\n"
        before = self.state()
        result = self.pilcrow("review", "--rev", "HEAD", "--all", code=1)
        self.assertEqual(result.stdout.decode("utf-8"), expected)
        self.assertEqual(result.stderr, b"")
        self.assertEqual(self.out("--format", "markdown", "--rev", "HEAD", "--all", code=1),
                         "- Conflicted: `a.docx` (review it with `pilcrow review --conflict --all`)\n\n"
                         "- Conflicted: `docs/b c.docx` (review it with `pilcrow review --conflict --all`)\n")
        # With another revision, conflicted documents are listed the same way, in path order with the others.
        printed = self.out("--rev", "HEAD~1", "--all", code=1)
        single = self.out("--rev", "HEAD~1", "c.docx", code=1)
        self.assertEqual(printed, f"Conflicted: a.docx {hint}\n\n{single}\nConflicted: docs/b c.docx {hint}\n")
        # From a subfolder, or with --root, only that scope, named by the path in the repository.
        self.assertEqual(self.out("--rev", "HEAD", "--all", code=1, cwd=self.repo / "docs"),
                         f"Conflicted: docs/b c.docx {hint}\n")
        self.assertEqual(self.out("--rev", "HEAD", "--all", "--root", "docs", code=1),
                         f"Conflicted: docs/b c.docx {hint}\n")
        self.assertEqual(self.state(), before)
        # The work tree's copy is not compared, even when it differs from ours.
        self.doc("a.docx", "Conflict junk.")
        self.assertEqual(self.out("--rev", "HEAD", "--all", code=1), expected)

    def test_a_document_touched_but_not_changed_is_not_listed_and_the_index_is_not_refreshed(self) -> None:
        self.doc("a.docx", "Committed.")
        self.doc("b.docx", "Edited later.")
        self.commit("first")
        index = self.repo / ".git" / "index"
        # Newer than the index, so Git cannot trust the stat information it recorded for these files.
        later = index.stat().st_mtime_ns + 5_000_000_000
        self.doc("b.docx", "Uncommitted edit.")
        for name in ("a.docx", "b.docx"):
            os.utime(self.repo / name, ns=(later, later))
        before = self.state()
        printed = self.out("--rev", "HEAD", "--all", code=1)
        self.assertTrue(printed.startswith("Review: HEAD:b.docx → b.docx\n"), printed)
        self.assertNotIn("a.docx", printed)
        self.assertEqual(self.state(), before)
        self.git("checkout", "--", "b.docx")
        os.utime(self.repo / "b.docx", ns=(later, later))
        before = self.state()
        self.assertEqual(self.out("--rev", "HEAD", "--all", code=0), NONE)
        self.assertEqual(self.state(), before)

    def test_two_revisions_do_not_read_the_index(self) -> None:
        self.conflicted_merge()
        expected = self.out("--rev", "main~1", "--rev", "feature", "--all", code=1)
        self.assertNotIn("Conflicted", expected)
        self.assertEqual(expected.count("Review: "), 2)
        self.assertEqual(self.out("--rev", "HEAD~1", "--rev", "HEAD", "--all", code=1).count("Review: "), 3)
        self.assertEqual(self.out("--rev", "main~1..feature", "--all", code=1), expected)
        self.assertNotIn("Conflicted", self.out("--rev", "feature...main", "--all", code=1))
        self.assertNotIn("Conflicted", self.out("--rev", "feature..", "--all", code=1))

    def test_help_shows_the_all_form(self) -> None:
        result = self.pilcrow("review", "--help", code=0)
        self.assertIn(b"--rev REV [--rev REV] --all", result.stdout)
        self.assertIn(b"--merge-base", result.stdout)

    def test_help_describes_ranges(self) -> None:
        result = self.pilcrow("review", "--help", code=0)
        help_text = b" ".join(result.stdout.split())
        self.assertIn(b"A..B (A to B) or A...B (from the merge base of A and B to B)", help_text)
        self.assertIn(b"an empty side means HEAD", help_text)


if __name__ == "__main__":
    unittest.main()
