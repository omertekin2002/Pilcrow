"""`pilcrow review --conflict PATH`: a DOCX that a merge, rebase, cherry-pick or revert left conflicted.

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
    from .test_cli import (
        COMMENTS_REL,
        PROJECT,
        comments_part,
        end,
        make_docx,
        paragraph,
        run,
        start,
    )
    from .test_textconv import tree
except ImportError:  # discovered with -s tests: the directory itself is on sys.path
    from test_cli import (  # type: ignore[no-redef]
        COMMENTS_REL,
        PROJECT,
        comments_part,
        end,
        make_docx,
        paragraph,
        run,
        start,
    )
    from test_textconv import tree  # type: ignore[no-redef]

sys.path.insert(0, str(PROJECT / "src"))
from pilcrow.review import MAX_DIFF_LINES, escape, overlaps  # noqa: E402

NO_OVERLAP = "No prose line was changed on both sides.\n"
BOTH = "Review metadata changed on both sides"
CLOSING = "Only the prose and review metadata Pilcrow extracts are compared (not a complete document comparison)."
FIRST = "The supplier shall deliver the goods within 30 days."
SECOND = "Payment is due on receipt."
THIRD = "Disputes go to arbitration."
FOURTH = "This agreement ends in 2027."
NO_BASE = ("Both sides added the document and there is no common base (no stage 1), "
           "so ours is compared with theirs directly.")
LFS = b"version https://git-lfs.github.com/spec/v1\noid sha256:" + b"0" * 64 + b"\nsize 1234\n"


class OverlapTests(unittest.TestCase):
    """The "Both sides changed" lines, from three prose texts."""

    def test_separate_changes_do_not_overlap(self) -> None:
        self.assertEqual(overlaps("a\nb\nc\nd\n", "A\nb\nc\nd\n", "a\nb\nc\nD\n"), [])

    def test_one_line_changed_on_both_sides(self) -> None:
        self.assertEqual(overlaps("a\nb\nc\n", "a\nB1\nc\n", "a\nB2\nc\n"),
                         ["~ base line 2:", "  base: b", "  ours: B1", "  theirs: B2"])

    def test_a_deletion_against_an_edit(self) -> None:
        self.assertEqual(overlaps("a\nb\nc\n", "a\nc\n", "a\nB\nc\n"),
                         ["~ base line 2:", "  base: b", "  ours: (no lines)", "  theirs: B"])

    def test_insertions_at_the_same_base_position(self) -> None:
        self.assertEqual(overlaps("a\nb\n", "a\nx\nb\n", "a\ny\nb\n"),
                         ["~ before base line 2:", "  base: (no lines)", "  ours: x", "  theirs: y"])
        self.assertEqual(overlaps("a\n", "a\nx\n", "a\ny\n"),
                         ["~ at the end of the base:", "  base: (no lines)", "  ours: x", "  theirs: y"])
        # Insertions at different positions do not overlap.
        self.assertEqual(overlaps("a\nb\nc\n", "x\na\nb\nc\n", "a\nb\nc\ny\n"), [])

    def test_an_insertion_next_to_a_change_on_the_other_side(self) -> None:
        self.assertEqual(overlaps("a\nb\nc\n", "a\nx\nb\nc\n", "a\nB\nc\n"),
                         ["~ base line 2:", "  base: b", "  ours: x", "  ours: b", "  theirs: B"])

    def test_a_range_spanning_changes_on_the_other_side(self) -> None:
        # Ours rewrites lines 2-4; theirs changes 2 and 4: one block, with each side's lines for all of it.
        self.assertEqual(overlaps("a\nb\nc\nd\ne\n", "a\nX\nY\nZ\ne\n", "a\nB\nc\nD\ne\n"),
                         ["~ base lines 2–4:", "  base: b", "  base: c", "  base: d",
                          "  ours: X", "  ours: Y", "  ours: Z", "  theirs: B", "  theirs: c", "  theirs: D"])

    def test_the_same_change_on_both_sides_says_so(self) -> None:
        self.assertEqual(overlaps("a\nb\n", "a\nB\n", "a\nB\n"),
                         ["~ base line 2 (the same change on both sides):", "  base: b", "  ours: B", "  theirs: B"])

    def test_blank_lines_have_no_trailing_space(self) -> None:
        self.assertEqual(overlaps("a\n\nb\n", "a\nb\n", "a\nx\nb\n"),
                         ["~ base line 2:", "  base:", "  ours: (no lines)", "  theirs: x"])

    def test_word_diff_aligns_as_its_side_reports_do(self) -> None:
        # With marks, a side report aligns renumbered clauses as NumberedLines does; the overlap
        # must use the same alignment, or both reports can change base line 1 while it says none did.
        base = "1. The party shall pay.\n2. The party shall pay.\n3. The party shall pay.\n"
        ours = "1. The party shall pay.\n2. The party shall pay.\n"
        theirs = "1. The party may pay.\n2. The party shall pay.\n3. The party shall pay.\n"
        self.assertEqual(overlaps(base, ours, theirs, marks=True)[0], "~ base line 1:")

    def test_the_list_is_capped(self) -> None:
        count = MAX_DIFF_LINES // 4 + 100  # each line changed on both sides gives four lines
        base = "".join(f"line {n}\nkeep {n}\n" for n in range(count))
        ours = "".join(f"ours {n}\nkeep {n}\n" for n in range(count))
        theirs = "".join(f"theirs {n}\nkeep {n}\n" for n in range(count))
        lines = overlaps(base, ours, theirs)
        self.assertEqual(lines[:4], ["~ base line 1:", "  base: line 0", "  ours: ours 0", "  theirs: theirs 0"])
        self.assertEqual(lines[MAX_DIFF_LINES:], ["… 400 more lines omitted"])


class ReviewConflictTests(unittest.TestCase):
    def setUp(self) -> None:
        if shutil.which("git") is None:
            self.skipTest("git is not installed")
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-review-conflict-")
        self.addCleanup(self.temp.cleanup)
        base = Path(self.temp.name)
        self.repo = base / "repo"
        self.repo.mkdir()
        self.outside = base / "outside"  # not in any repository: GIT_CEILING_DIRECTORIES stops the search
        self.outside.mkdir()
        self.tmp = base / "tmp"  # an empty temporary directory for every process, to show nothing is written there
        self.tmp.mkdir()
        self.env = {**os.environ, "TMPDIR": str(self.tmp), "TEMP": str(self.tmp), "TMP": str(self.tmp),
                    "GIT_CEILING_DIRECTORIES": str(base), "GIT_EDITOR": "true"}
        self.env["PYTHONPATH"] = os.pathsep.join((str(PROJECT / "src"), self.env.get("PYTHONPATH", "")))
        # tree() lists .git too, so stop the background maintenance and auto-gc that `git commit` can start.
        for args in (("init", "-q", "-b", "main"), ("config", "user.name", "Pilcrow Test"),
                     ("config", "user.email", "pilcrow@example.invalid"), ("config", "commit.gpgsign", "false"),
                     ("config", "maintenance.auto", "false"), ("config", "gc.auto", "0"),
                     ("config", "rerere.enabled", "false")):
            self.git(*args)
        # What `pilcrow setup` writes: DOCX files never merge line by line.
        (self.repo / ".gitattributes").write_text("*.[dD][oO][cC][xX] -merge\n", encoding="utf-8")

    def git(self, *args: str, code: int = 0) -> str:
        result = subprocess.run(["git", *args], cwd=self.repo, env=self.env, capture_output=True, timeout=60)
        self.assertEqual(result.returncode, code, result.stderr)
        return result.stdout.decode("utf-8")

    def commit(self, message: str) -> str:
        self.git("add", "-A")
        self.git("commit", "-q", "--allow-empty", "-m", message)
        return self.git("rev-parse", "HEAD").strip()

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

    def out(self, *args: str | Path, code: int = 1, cwd: Path | None = None) -> str:
        result = self.pilcrow("review", "--conflict", *args, code=code, cwd=cwd)
        self.assertEqual(result.stderr, b"")
        return result.stdout.decode("utf-8")

    def error(self, *args: str | Path, cwd: Path | None = None) -> str:
        result = self.pilcrow("review", "--conflict", *args, code=2, cwd=cwd)
        self.assertEqual(result.stdout, b"")
        return result.stderr.decode("utf-8").replace("\r\n", "\n")  # Windows writes CRLF to stderr

    def state(self) -> tuple[object, ...]:
        """Every file in the work tree and .git (size and mtime), the index bytes, status, refs and the temp dir."""
        status = subprocess.run(["git", "--no-optional-locks", "status", "--porcelain=v2"], cwd=self.repo,
                                env=self.env, capture_output=True, timeout=60).stdout
        refs = self.git("for-each-ref")
        return tree(self.repo), (self.repo / ".git" / "index").read_bytes(), status, refs, tree(self.tmp)

    def diverge(self, ours: tuple[str, ...], theirs: tuple[str, ...], path: str = "doc.docx",
                base: tuple[str, ...] = (FIRST, SECOND, THIRD, FOURTH)) -> None:
        """main and feature each edit ``path`` from a shared base; main is checked out."""
        self.doc(path, *base)
        self.commit("base")
        self.git("checkout", "-q", "-b", "feature")
        self.doc(path, *theirs)
        self.commit("feature")
        self.git("checkout", "-q", "main")
        self.doc(path, *ours)
        self.commit("main")

    def merge(self, *args: str, **kwargs: tuple[str, ...]) -> None:
        self.diverge(*args, **kwargs)  # type: ignore[arg-type]
        self.git("merge", "-q", "feature", code=1)

    def sections(self, report: str) -> tuple[str, str, str]:
        """The report's conflict part, ours report and theirs report."""
        head, rest = report.split("\n\nOurs (base → stage 2): ", 1)
        ours, theirs = rest.split("\n\nTheirs (base → stage 3): ", 1)
        return head, ours, theirs

    def test_a_merge_that_edits_different_sentences(self) -> None:
        self.merge((FIRST.replace("30", "60"), SECOND, THIRD, FOURTH),
                   (FIRST, SECOND, THIRD, FOURTH.replace("2027", "2028")))
        before = self.state()
        report = self.out("doc.docx")
        self.assertEqual(self.state(), before)
        head, ours, theirs = self.sections(report)
        feature = self.git("rev-parse", "--short", "feature").strip()
        self.assertEqual(head, "Conflict: doc.docx (stage 1: base, stage 2: ours, stage 3: theirs)\n"
                               f"Operation: merge MERGE_HEAD {feature}; ours (stage 2) is HEAD, "
                               "theirs (stage 3) is the branch being merged\n\n" + NO_OVERLAP + CLOSING)
        self.assertIn("-" + FIRST + "\n+" + FIRST.replace("30", "60") + "\n", ours)
        self.assertNotIn("2028", ours)
        self.assertIn("-" + FOURTH + "\n+" + FOURTH.replace("2027", "2028") + "\n", theirs)
        self.assertNotIn("60 days", theirs)
        # Each side's report is the one `review OLD NEW` prints for the same files.
        self.assertTrue(ours.startswith("doc.docx\n\nProse:\n--- OLD\n+++ NEW\n"), ours)
        self.assertTrue(report.endswith(CLOSING + "\n"))

    def test_a_merge_that_edits_the_same_sentence(self) -> None:
        self.merge((FIRST.replace("30", "60"), SECOND, THIRD, FOURTH),
                   (FIRST.replace("shall", "may"), SECOND, THIRD, FOURTH))
        head = self.sections(self.out("doc.docx"))[0]
        self.assertIn("\n\nBoth sides changed:\n~ base line 1:\n"
                      f"  base: {FIRST}\n  ours: {FIRST.replace('30', '60')}\n"
                      f"  theirs: {FIRST.replace('shall', 'may')}\n\n{CLOSING}", head)
        self.assertNotIn("No prose line", head)

    def test_insertions_at_the_same_position(self) -> None:
        self.merge((FIRST, SECOND, "Ours adds a clause.", THIRD, FOURTH),
                   (FIRST, SECOND, "Theirs adds a clause.", THIRD, FOURTH))
        head = self.sections(self.out("doc.docx"))[0]
        self.assertIn("Both sides changed:\n~ before base line ", head)
        self.assertIn("  base: (no lines)\n", head)
        self.assertIn("  ours: Ours adds a clause.\n", head)
        self.assertIn("  theirs: Theirs adds a clause.\n", head)

    def commented(self, note: str) -> None:
        body = f"<w:p>{run('The ')}{start('1')}{run('first sentence.')}{end('1')}</w:p>" + paragraph(SECOND)
        make_docx(self.repo / "doc.docx", body, extra={"word/comments.xml": comments_part({"1": note})},
                  relationships=COMMENTS_REL)

    def test_metadata_changed_on_both_sides(self) -> None:
        self.commented("Note.")
        self.commit("base")
        self.git("checkout", "-q", "-b", "feature")
        self.commented("Theirs note.")
        self.commit("feature")
        self.git("checkout", "-q", "main")
        self.commented("Ours note.")
        self.commit("main")
        self.git("merge", "-q", "feature", code=1)
        head, ours, theirs = self.sections(self.out("doc.docx"))
        self.assertTrue(head.endswith(f"\n\n{NO_OVERLAP}Review metadata changed on both sides: Comments\n{CLOSING}"),
                        head)
        self.assertIn('"Ours note."', ours)
        self.assertIn('"Theirs note."', theirs)

    def test_moved_prose_is_reported_per_side_but_never_as_metadata(self) -> None:
        """Issue #145: both sides moving prose is a prose change, already in the overlap list."""
        fifth = "Notices go by email."
        self.merge((THIRD, FOURTH, FIRST, SECOND, fifth), (THIRD, FOURTH, fifth, FIRST, SECOND),
                   base=(FIRST, SECOND, THIRD, FOURTH, fifth))
        report = self.out("doc.docx")
        head, ours, theirs = self.sections(report)
        self.assertNotIn("Moved prose", head)
        self.assertNotIn(BOTH, head)
        self.assertIn("\n\nMoved prose:\n~ ", ours)
        self.assertIn("\n\nMoved prose:\n~ ", theirs)
        markdown = self.pilcrow("review", "--format", "markdown", "--conflict", "doc.docx",
                                code=1).stdout.decode("utf-8")
        self.assertEqual(markdown.count("### Moved prose"), 2)
        self.assertNotIn(BOTH, markdown)

    def test_a_rebase_names_the_upstream_ours_and_the_replayed_commit_theirs(self) -> None:
        self.diverge((FIRST.replace("30", "60"), SECOND, THIRD, FOURTH),
                     (FIRST.replace("shall", "may"), SECOND, THIRD, FOURTH))
        replayed = self.git("rev-parse", "--short", "feature").strip()
        self.git("checkout", "-q", "feature")
        self.git("rebase", "-q", "main", code=1)
        head, ours, theirs = self.sections(self.out("doc.docx"))
        self.assertIn(f"\nOperation: rebase REBASE_HEAD {replayed}; ours (stage 2) is the branch being rebased onto, "
                      "theirs (stage 3) is the commit being replayed\n", head)
        # Checked against the content: ours holds main's edit, theirs the replayed feature commit's.
        self.assertIn("+" + FIRST.replace("30", "60") + "\n", ours)
        self.assertIn("+" + FIRST.replace("shall", "may") + "\n", theirs)
        self.git("rebase", "--abort")

    def test_a_cherry_pick_reads_the_picked_commits_parent_as_the_base(self) -> None:
        # feature edits the first sentence twice; picking the second edit onto main, whose
        # own edit differs, uses the first edit as the base, not the merge base.
        self.doc("doc.docx", FIRST, SECOND)
        self.commit("base")
        self.git("checkout", "-q", "-b", "feature")
        self.doc("doc.docx", "Parent of the picked commit.", SECOND)
        self.commit("first edit")
        self.doc("doc.docx", "The picked commit.", SECOND)
        picked = self.commit("second edit")
        self.git("checkout", "-q", "main")
        self.doc("doc.docx", "Main's edit.", SECOND)
        self.commit("main")
        self.git("cherry-pick", picked, code=1)
        head, ours, theirs = self.sections(self.out("doc.docx"))
        self.assertIn(f"\nOperation: cherry-pick CHERRY_PICK_HEAD {picked[:7]}", head)
        self.assertIn("base (stage 1) is the picked commit's parent", head)
        self.assertIn("-Parent of the picked commit.\n+Main's edit.\n", ours)
        self.assertIn("-Parent of the picked commit.\n+The picked commit.\n", theirs)
        self.assertNotIn(FIRST, ours + theirs)

    def test_a_revert(self) -> None:
        self.doc("doc.docx", FIRST, SECOND)
        self.commit("base")
        self.doc("doc.docx", "Reverted edit.", SECOND)
        reverted = self.commit("edit")
        self.doc("doc.docx", "Later edit.", SECOND)
        self.commit("later")
        self.git("revert", "--no-edit", reverted, code=1)
        head, ours, theirs = self.sections(self.out("doc.docx"))
        self.assertIn("\nOperation: revert REVERT_HEAD ", head)
        self.assertIn("-Reverted edit.\n+Later edit.\n", ours)
        self.assertIn("-Reverted edit.\n+" + FIRST + "\n", theirs)

    def test_a_path_with_spaces_and_brackets_from_a_subdirectory(self) -> None:
        name = "[draft] report.docx"  # Windows allows no "*" in a file name
        path = f"my docs/{name}"
        self.merge((FIRST.replace("30", "60"),), (FIRST.replace("shall", "may"),), path=path, base=(FIRST,))
        folder = self.repo / "my docs"
        report = self.out(name, cwd=folder)
        self.assertTrue(report.startswith(f"Conflict: {name} (stage 1"), report)
        self.assertIn("~ base line 1:", report)
        # The same document named from the top, and from a sibling folder.
        from_top = Path("my docs", name)
        self.assertEqual(self.out(from_top).replace(str(from_top), name), report)
        (self.repo / "other").mkdir()
        self.assertIn("~ base line 1:", self.out(Path("..", "my docs", name), cwd=self.repo / "other"))
        # A glob that would match it names no conflicted path: the path is literal.
        self.assertIn("not a conflicted path", self.error("[[]draft] report.docx", cwd=folder))

    def test_the_work_tree_copy_is_not_read(self) -> None:
        self.merge((FIRST.replace("30", "60"), SECOND), (FIRST.replace("shall", "may"), SECOND),
                   base=(FIRST, SECOND))
        expected = self.out("doc.docx")
        (self.repo / "doc.docx").write_bytes(b"<<<<<<< HEAD\nconflict junk\n>>>>>>> feature\n")
        self.assertEqual(self.out("doc.docx"), expected)
        (self.repo / "doc.docx").unlink()
        before = self.state()
        self.assertEqual(self.out("doc.docx"), expected)
        self.assertEqual(self.state(), before)

    def test_formats_and_word_diff_are_deterministic(self) -> None:
        self.merge((FIRST.replace("30", "60"), SECOND, THIRD, FOURTH),
                   (FIRST.replace("shall", "may"), SECOND, THIRD, FOURTH.replace("2027", "2028")))
        before = self.state()
        for args in ((), ("--format", "markdown"), ("--word-diff",), ("--format", "markdown", "--word-diff")):
            first = self.pilcrow("review", "--conflict", *args, "doc.docx", code=1).stdout
            self.assertEqual(self.pilcrow("review", *args, "--conflict", "doc.docx", code=1).stdout, first)
        self.assertEqual(self.state(), before)
        markdown = self.out("--format", "markdown", "--word-diff", "doc.docx")
        self.assertTrue(markdown.startswith("## Conflict: `doc.docx`\n\n"), markdown)
        self.assertIn("\n\n### Both sides changed\n\n```text\n~ base line 1:\n", markdown)
        self.assertIn("\n\n## Ours (base → stage 2): `doc.docx`\n\n### Prose\n\n```diff\n", markdown)
        self.assertIn("\n\n## Theirs (base → stage 3): `doc.docx`\n\n### Prose\n\n```diff\n", markdown)
        # --word-diff marks both reports.
        self.assertIn("~ The supplier shall deliver the goods within [-30-]{+60+} days.", markdown)
        self.assertIn("~ This agreement ends in [-2027-]{+2028+}.", markdown)
        self.assertIn("~ The supplier [-shall-]{+may+} deliver", self.out("--word-diff", "doc.docx"))

    def test_sides_with_no_supported_change_exit_zero(self) -> None:
        # Both sides re-saved the document with other bytes but the same prose and metadata.
        core = ('<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
                'xmlns:dcterms="http://purl.org/dc/terms/"><dcterms:modified>2031-01-01T00:00:00Z</dcterms:modified>'
                '</cp:coreProperties>')
        self.doc("doc.docx", FIRST)
        self.commit("base")
        self.git("checkout", "-q", "-b", "feature")
        make_docx(self.repo / "doc.docx", paragraph(FIRST), churn=True)
        self.commit("feature")
        self.git("checkout", "-q", "main")
        make_docx(self.repo / "doc.docx", paragraph(FIRST), extra={"docProps/core.xml": core})
        self.commit("main")
        self.git("merge", "-q", "feature", code=1)
        head, ours, theirs = self.sections(self.out("doc.docx", code=0))
        self.assertTrue(head.endswith("\n\n" + NO_OVERLAP + CLOSING), head)
        self.assertIn("No supported prose or review changes detected", ours)
        self.assertIn("No supported prose or review changes detected", theirs)

    def test_a_path_that_is_not_conflicted(self) -> None:
        self.merge((FIRST.replace("30", "60"),), (FIRST.replace("shall", "may"),), base=(FIRST,))
        self.doc("clean.docx", FIRST)
        self.git("add", "clean.docx")
        self.assertEqual(self.error("clean.docx"),
                         "error: clean.docx: not a conflicted path; the index has no unmerged entries for it\n")
        self.assertIn("not a conflicted path", self.error("missing.docx"))

    def test_a_path_outside_a_repository(self) -> None:
        make_docx(self.outside / "doc.docx", paragraph(FIRST))
        self.assertIn("not a git repository", self.error("doc.docx", cwd=self.outside))

    # Modify/delete and add/add: two stages.

    def delete_on(self, deleter: str, kept: tuple[str, ...] = (FIRST.replace("30", "60"), SECOND),
                  base: tuple[str, ...] = (FIRST, SECOND)) -> None:
        """main and feature diverge from ``base``: ``deleter`` (a branch) deletes doc.docx, the other edits it."""
        self.doc("doc.docx", *base)
        self.commit("base")
        self.git("checkout", "-q", "-b", "feature")
        for branch in ("feature", "main"):
            self.git("checkout", "-q", branch)
            if branch == deleter:
                self.git("rm", "-q", "doc.docx")
            else:
                self.doc("doc.docx", *kept)
            self.commit(branch)

    def add_on_both(self, ours: tuple[str, ...], theirs: tuple[str, ...]) -> None:
        """main and feature each add doc.docx; main is checked out."""
        self.commit("empty")
        self.git("checkout", "-q", "-b", "feature")
        self.doc("doc.docx", *theirs)
        self.commit("feature")
        self.git("checkout", "-q", "main")
        self.doc("doc.docx", *ours)
        self.commit("main")

    def operation(self, kind: str, head: str) -> str:
        return {"merge": f"Operation: merge MERGE_HEAD {head}; ours (stage 2) is HEAD, "
                         "theirs (stage 3) is the branch being merged",
                "rebase": f"Operation: rebase REBASE_HEAD {head}; ours (stage 2) is the branch being rebased "
                          "onto, theirs (stage 3) is the commit being replayed"}[kind]

    def test_modify_delete_where_theirs_deleted(self) -> None:
        self.delete_on("feature")
        self.git("merge", "-q", "feature", code=1)
        self.assertEqual(self.git("ls-files", "-u").count("\n"), 2)
        before = self.state()
        report = self.out("doc.docx")
        self.assertEqual(self.state(), before)
        feature = self.git("rev-parse", "--short", "feature").strip()
        head, ours = report.split("\n\nOurs (base → stage 2): doc.docx\n\n", 1)
        self.assertEqual(head, "Conflict: doc.docx (stage 1: base, stage 2: ours)\n"
                               f"{self.operation('merge', feature)}\n\n"
                               "Theirs (stage 3) deleted the document; ours (stage 2) changed it.\n" + CLOSING)
        # The side's report is the one `review OLD NEW` prints for the base and ours.
        self.assertTrue(ours.startswith("Prose:\n--- OLD\n+++ NEW\n"), ours)
        self.assertIn("-" + FIRST + "\n+" + FIRST.replace("30", "60") + "\n", ours)
        self.assertNotIn("Theirs (base", report)
        self.assertNotIn("Both sides changed", report)
        self.assertNotIn("No prose line", report)
        self.assertIn("~ The supplier shall deliver the goods within [-30-]{+60+} days.",
                      self.out("--word-diff", "doc.docx"))
        markdown = self.out("--format", "markdown", "doc.docx")
        self.assertEqual(markdown.split("\n\n")[:5],
                         ["## Conflict: `doc.docx`", escape("Stages: stage 1: base, stage 2: ours"),
                          escape(self.operation("merge", feature)),
                          escape("Theirs (stage 3) deleted the document; ours (stage 2) changed it."), escape(CLOSING)])
        self.assertIn("\n\n## Ours (base → stage 2): `doc.docx`\n\n### Prose\n\n```diff\n", markdown)
        self.assertEqual(self.state(), before)

    def test_modify_delete_where_ours_deleted(self) -> None:
        self.delete_on("main")
        self.git("merge", "-q", "feature", code=1)
        before = self.state()
        report = self.out("doc.docx")
        self.assertEqual(self.state(), before)
        head, theirs = report.split("\n\nTheirs (base → stage 3): doc.docx\n\n", 1)
        self.assertTrue(head.startswith("Conflict: doc.docx (stage 1: base, stage 3: theirs)\nOperation: merge "),
                        head)
        self.assertTrue(head.endswith("\n\nOurs (stage 2) deleted the document; theirs (stage 3) changed it.\n"
                                      + CLOSING), head)
        self.assertIn("-" + FIRST + "\n+" + FIRST.replace("30", "60") + "\n", theirs)
        self.assertNotIn("Ours (base", report)
        self.assertIn("[-30-]{+60+}", self.out("--format", "markdown", "--word-diff", "doc.docx"))
        self.assertEqual(self.state(), before)

    def test_a_rebase_where_the_upstream_deleted_the_document(self) -> None:
        # feature edits the document, main deletes it; rebasing feature onto main makes
        # ours (stage 2) the deleting upstream and theirs (stage 3) the replayed edit.
        self.delete_on("main")
        replayed = self.git("rev-parse", "--short", "feature").strip()
        self.git("checkout", "-q", "feature")
        self.git("rebase", "-q", "main", code=1)
        before = self.state()
        report = self.out("doc.docx")
        self.assertEqual(self.state(), before)
        self.assertTrue(report.startswith("Conflict: doc.docx (stage 1: base, stage 3: theirs)\n"
                                          f"{self.operation('rebase', replayed)}\n\n"
                                          "Ours (stage 2) deleted the document; theirs (stage 3) changed it.\n"),
                        report)
        self.assertIn("\n\nTheirs (base → stage 3): doc.docx\n\n", report)
        self.assertIn("+" + FIRST.replace("30", "60") + "\n", report)
        self.git("rebase", "--abort")

    def test_modify_delete_exits_one_even_when_the_kept_side_shows_no_change(self) -> None:
        # The kept side changed only bytes Pilcrow does not compare; the deletion is still a change.
        self.doc("doc.docx", FIRST)
        self.commit("base")
        self.git("checkout", "-q", "-b", "feature")
        self.git("rm", "-q", "doc.docx")
        self.commit("feature")
        self.git("checkout", "-q", "main")
        make_docx(self.repo / "doc.docx", paragraph(FIRST), churn=True)
        self.commit("main")
        self.git("merge", "-q", "feature", code=1)
        report = self.out("doc.docx", code=1)
        self.assertIn("Theirs (stage 3) deleted the document", report)
        self.assertIn("No supported prose or review changes detected", report)

    def test_add_add_compares_ours_with_theirs(self) -> None:
        self.add_on_both((FIRST.replace("30", "60"), SECOND), (FIRST.replace("shall", "may"), SECOND))
        self.git("merge", "-q", "feature", code=1)
        self.assertEqual(sorted(line.split()[2] for line in self.git("ls-files", "-u").splitlines()), ["2", "3"])
        before = self.state()
        report = self.out("doc.docx")
        self.assertEqual(self.state(), before)
        feature = self.git("rev-parse", "--short", "feature").strip()
        head, between = report.split("\n\nOurs → theirs (stage 2 → stage 3): doc.docx\n\n", 1)
        self.assertEqual(head, "Conflict: doc.docx (stage 2: ours, stage 3: theirs)\n"
                               f"{self.operation('merge', feature)}\n\n{NO_BASE}\n{CLOSING}")
        self.assertIn("-" + FIRST.replace("30", "60") + "\n+" + FIRST.replace("shall", "may") + "\n", between)
        self.assertNotIn("Both sides changed", report)
        self.assertIn("~ The supplier [-shall-]{+may+} deliver the goods within [-60-]{+30+} days.",
                      self.out("--word-diff", "doc.docx"))
        markdown = self.out("--format", "markdown", "--word-diff", "doc.docx")
        self.assertTrue(markdown.startswith("## Conflict: `doc.docx`\n\n"
                                            f"{escape('Stages: stage 2: ours, stage 3: theirs')}\n\n"), markdown)
        self.assertIn(f"\n\n{escape(NO_BASE)}\n\n{escape(CLOSING)}\n\n", markdown)
        self.assertIn("\n\n## Ours → theirs (stage 2 → stage 3): `doc.docx`\n\n### Prose\n\n```diff\n", markdown)
        self.assertIn("[-shall-]{+may+}", markdown)
        self.assertEqual(self.state(), before)

    def test_add_add_with_the_same_prose_exits_zero(self) -> None:
        core = ('<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
                'xmlns:dcterms="http://purl.org/dc/terms/"><dcterms:modified>2031-01-01T00:00:00Z</dcterms:modified>'
                '</cp:coreProperties>')
        self.commit("empty")
        self.git("checkout", "-q", "-b", "feature")
        make_docx(self.repo / "doc.docx", paragraph(FIRST), churn=True)
        self.commit("feature")
        self.git("checkout", "-q", "main")
        make_docx(self.repo / "doc.docx", paragraph(FIRST), extra={"docProps/core.xml": core})
        self.commit("main")
        self.git("merge", "-q", "feature", code=1)
        report = self.out("doc.docx", code=0)
        self.assertIn("\n\nOurs → theirs (stage 2 → stage 3): doc.docx\n\n", report)
        self.assertIn("No supported prose or review changes detected", report)
        self.out("--format", "markdown", "doc.docx", code=0)

    def test_two_stage_formats_and_word_diff_are_deterministic(self) -> None:
        self.add_on_both((FIRST, SECOND), (FIRST.replace("30", "60"), SECOND))
        self.git("merge", "-q", "feature", code=1)
        for args in ((), ("--format", "markdown"), ("--word-diff",), ("--format", "markdown", "--word-diff")):
            first = self.pilcrow("review", "--conflict", *args, "doc.docx", code=1).stdout
            self.assertEqual(self.pilcrow("review", *args, "--conflict", "doc.docx", code=1).stdout, first)

    def test_a_single_stage_left(self) -> None:
        # Git leaves one stage after some rename conflicts; build that index directly.
        self.doc("doc.docx", FIRST)
        oid = self.git("hash-object", "-w", "doc.docx").strip()
        (self.repo / "doc.docx").unlink()
        subprocess.run(["git", "update-index", "--index-info"], cwd=self.repo, env=self.env, check=True,
                       input=f"100644 {oid} 2\tdoc.docx\n".encode(), timeout=60)
        self.assertEqual(self.error("doc.docx"),
                         "error: doc.docx: the index holds only stage 2 (ours), no stage 1 (base) or "
                         "stage 3 (theirs); there is no other version to compare it with\n")

    def test_modify_delete_with_an_lfs_pointer(self) -> None:
        self.doc("doc.docx", FIRST)
        self.commit("base")
        self.git("checkout", "-q", "-b", "feature")
        self.git("rm", "-q", "doc.docx")
        self.commit("feature")
        self.git("checkout", "-q", "main")
        (self.repo / "doc.docx").write_bytes(LFS)
        self.commit("main")
        self.git("merge", "-q", "feature", code=1)
        message = self.error("doc.docx")
        self.assertTrue(message.startswith("error: doc.docx, stage 2 (ours): "), message)
        self.assertIn("it is a Git LFS pointer, not the document", message)
        self.assertEqual(message.count("\n"), 1)

    def test_add_add_with_a_symlink_or_submodule_stage(self) -> None:
        self.commit("empty")
        self.git("checkout", "-q", "-b", "feature")
        self.doc("doc.docx", "Theirs.")
        self.commit("feature")
        self.git("checkout", "-q", "main")
        self.doc("doc.docx", "Ours.")
        self.commit("main")
        self.git("merge", "-q", "feature", code=1)
        theirs = self.git("rev-parse", "feature:doc.docx").strip()
        commit = self.git("rev-parse", "HEAD").strip()
        for mode, kind, oid in (("120000", "a symlink", theirs), ("160000", "a submodule", commit)):
            # Replace ours (stage 2) with a non-file entry, keeping theirs (stage 3).
            subprocess.run(["git", "update-index", "--index-info"], cwd=self.repo, env=self.env, check=True,
                           input=f"{mode} {oid} 2\tdoc.docx\n".encode(), timeout=60)
            self.assertEqual(self.error("doc.docx"), f"error: doc.docx: stage 2 (ours) is {kind}, not a file\n")

    def test_a_git_lfs_pointer_stage(self) -> None:
        self.doc("doc.docx", FIRST)
        self.commit("base")
        self.git("checkout", "-q", "-b", "feature")
        (self.repo / "doc.docx").write_bytes(LFS)
        self.commit("feature")
        self.git("checkout", "-q", "main")
        self.doc("doc.docx", "Ours.")
        self.commit("main")
        self.git("merge", "-q", "feature", code=1)
        message = self.error("doc.docx")
        self.assertTrue(message.startswith("error: doc.docx, stage 3 (theirs): "), message)
        self.assertIn("it is a Git LFS pointer, not the document", message)
        self.assertEqual(message.count("\n"), 1)

    def test_a_stage_that_is_not_a_file(self) -> None:
        if not hasattr(os, "symlink"):
            self.skipTest("no symlinks")
        try:
            os.symlink("base-target", self.repo / "doc.docx")
        except OSError:
            self.skipTest("cannot create symlinks here")
        self.commit("base")
        self.git("checkout", "-q", "-b", "feature")
        (self.repo / "doc.docx").unlink()
        os.symlink("theirs-target", self.repo / "doc.docx")
        self.commit("feature")
        self.git("checkout", "-q", "main")
        (self.repo / "doc.docx").unlink()
        os.symlink("ours-target", self.repo / "doc.docx")
        self.commit("main")
        self.git("merge", "-q", "feature", code=1)
        self.assertEqual(self.error("doc.docx"), "error: doc.docx: stage 1 (base) is a symlink, not a file\n")

    def test_conflict_excludes_the_other_forms(self) -> None:
        for args in (("--rev", "HEAD", "doc.docx"), ("--merge-base", "doc.docx"),
                     ("--root", ".", "doc.docx"), ("a.docx", "b.docx"), (),
                     ("--all", "doc.docx"), ("--all", "--rev", "HEAD"), ("--all", "--merge-base"),
                     ("--all", "--rev", "HEAD", "--merge-base", "--root", ".")):
            with self.subTest(args=args):
                result = self.pilcrow("review", "--conflict", *args, code=2)
                self.assertEqual(result.stdout, b"")
                self.assertIn(b"--conflict", result.stderr)
                self.assertIn(b"usage:", result.stderr)
        self.assertIn(b"--conflict --all reviews every conflicted DOCX; give no PATH",
                      self.pilcrow("review", "--conflict", "--all", "doc.docx", code=2).stderr)
        self.assertIn(b"drop --rev, --merge-base",
                      self.pilcrow("review", "--conflict", "--all", "--rev", "HEAD", "--merge-base", code=2).stderr)
        self.assertIn(b"drop --root", self.pilcrow("review", "--conflict", "--root", ".", "doc.docx", code=2).stderr)

    # --conflict --all: every conflicted DOCX within a scope.

    def all_out(self, *args: str | Path, code: int = 1, cwd: Path | None = None) -> str:
        result = self.pilcrow("review", "--conflict", "--all", *args, code=code, cwd=cwd)
        self.assertEqual(result.stderr, b"")
        return result.stdout.decode("utf-8")

    def single(self, *args: str, path: str) -> str:
        """``--conflict PATH``'s report for ``path``, naming it as ``--all`` does: by its ``/``-separated path.

        The single-path form names the document as given, which is ``docs\\b c.docx`` on Windows.
        """
        return self.out(*args, path).replace(str(Path(path)), path)

    def companion(self, path: str, text: str) -> None:
        target = self.repo / ".pilcrow" / f"{path}.prose.md"
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(text, encoding="utf-8")

    def merge_several(self) -> None:
        """main and feature each edit a.docx, "docs/b c.docx" and their companions; c.docx merges cleanly."""
        with (self.repo / ".gitattributes").open("a", encoding="utf-8") as handle:
            handle.write(".pilcrow/** text eol=lf -merge\n")
        for path in ("a.docx", "docs/b c.docx"):
            self.doc(path, FIRST, SECOND)
            self.companion(path, f"{FIRST}\n{SECOND}\n")
        self.doc("c.docx", THIRD)
        self.commit("base")
        self.git("checkout", "-q", "-b", "feature")
        for path in ("a.docx", "docs/b c.docx"):
            self.doc(path, FIRST.replace("shall", "may"), SECOND)
            self.companion(path, "theirs\n")
        self.commit("feature")
        self.git("checkout", "-q", "main")
        for path in ("a.docx", "docs/b c.docx"):
            self.doc(path, FIRST.replace("30", "60"), SECOND)
            self.companion(path, "ours\n")
        self.doc("c.docx", THIRD, FOURTH)  # changed on main only
        self.commit("main")
        self.git("merge", "-q", "feature", code=1)

    def test_all_reports_every_conflicted_document_in_path_order(self) -> None:
        self.merge_several()
        unmerged = self.git("ls-files", "-u")
        self.assertIn(".pilcrow/a.docx.prose.md", unmerged)  # the companions conflict too, and are left out
        self.assertNotIn("\tc.docx", unmerged)
        before = self.state()
        for flags in ((), ("--format", "markdown"), ("--word-diff",), ("--format", "markdown", "--word-diff")):
            with self.subTest(flags=flags):
                printed = self.all_out(*flags)
                first = self.single(*flags, path="a.docx")
                second = self.single(*flags, path="docs/b c.docx")
                # Each report is byte-identical to the single-path form, separated by a blank line.
                self.assertEqual(printed, f"{first}\n{second}")
                self.assertEqual(self.pilcrow("review", *flags, "--all", "--conflict", code=1).stdout,
                                 printed.encode("utf-8"))
                self.assertNotIn(".pilcrow", printed)
                self.assertNotIn("Conflict: c.docx", printed)
                self.assertNotIn(": `c.docx`", printed)
        self.assertIn("[-30-]{+60+}", self.all_out("--word-diff"))
        self.assertEqual(self.state(), before)

    def test_all_from_a_subdirectory_or_with_root(self) -> None:
        self.merge_several()
        expected = self.single(path="docs/b c.docx")
        self.assertTrue(expected.startswith("Conflict: docs/b c.docx (stage 1"), expected)
        before = self.state()
        self.assertEqual(self.all_out(cwd=self.repo / "docs"), expected)
        self.assertEqual(self.all_out("--root", "docs"), expected)
        self.assertEqual(self.all_out("--root", self.repo / "docs", cwd=self.outside), expected)
        self.assertEqual(self.state(), before)
        result = self.pilcrow("review", "--conflict", "--all", "--root", "missing", code=2)
        self.assertIn(b"error: --root is not an existing directory", result.stderr)

    def test_all_reports_modify_delete_and_add_add_with_a_three_stage_conflict(self) -> None:
        self.doc("a.docx", FIRST, SECOND)
        self.doc("m.docx", FIRST, SECOND)
        self.commit("base")
        self.git("checkout", "-q", "-b", "feature")
        self.doc("a.docx", FIRST.replace("shall", "may"), SECOND)
        self.git("rm", "-q", "m.docx")
        self.doc("n.docx", "Theirs adds it.")
        self.commit("feature")
        self.git("checkout", "-q", "main")
        self.doc("a.docx", FIRST.replace("30", "60"), SECOND)
        self.doc("m.docx", FIRST.replace("30", "60"), SECOND)
        self.doc("n.docx", "Ours adds it.")
        self.commit("main")
        # DOCX packages share most of their bytes: keep Git from pairing the deleted m with the added n.
        self.git("merge", "-q", "-X", "no-renames", "feature", code=1)
        before = self.state()
        printed = self.all_out()
        self.assertEqual(printed, "\n".join(self.out(path) for path in ("a.docx", "m.docx", "n.docx")))
        self.assertIn("Conflict: m.docx (stage 1: base, stage 2: ours)\n", printed)
        self.assertIn("Theirs (stage 3) deleted the document; ours (stage 2) changed it.\n", printed)
        self.assertIn("Conflict: n.docx (stage 2: ours, stage 3: theirs)\n", printed)
        self.assertEqual(self.state(), before)

    def test_all_in_a_rebase(self) -> None:
        self.merge_several()
        self.git("merge", "--abort")
        self.git("checkout", "-q", "feature")
        self.git("rebase", "-q", "main", code=1)
        printed = self.all_out()
        self.assertEqual(printed, f"{self.out('a.docx')}\n{self.single(path='docs/b c.docx')}")
        self.assertEqual(printed.count("\nOperation: rebase REBASE_HEAD "), 2)
        self.git("rebase", "--abort")

    def test_all_reports_the_others_when_one_cannot_be_reviewed(self) -> None:
        self.doc("a.docx", FIRST)
        self.doc("b.docx", FIRST)
        self.commit("base")
        self.git("checkout", "-q", "-b", "feature")
        self.doc("a.docx", FIRST.replace("shall", "may"))
        (self.repo / "b.docx").write_bytes(LFS)
        self.commit("feature")
        self.git("checkout", "-q", "main")
        self.doc("a.docx", FIRST.replace("30", "60"))
        self.doc("b.docx", "Ours.")
        self.commit("main")
        self.git("merge", "-q", "feature", code=1)
        # A path with a single stage left; Git leaves one after some rename conflicts.
        self.doc("single.docx", FIRST)
        oid = self.git("hash-object", "-w", "single.docx").strip()
        (self.repo / "single.docx").unlink()
        subprocess.run(["git", "update-index", "--index-info"], cwd=self.repo, env=self.env, check=True,
                       input=f"100644 {oid} 2\tsingle.docx\n".encode(), timeout=60)
        before = self.state()
        result = self.pilcrow("review", "--conflict", "--all", code=2)
        self.assertEqual(self.state(), before)
        self.assertEqual(result.stdout.decode("utf-8"), self.out("a.docx"))
        stderr = result.stderr.decode("utf-8").replace("\r\n", "\n")
        self.assertEqual(stderr, self.error("b.docx") + self.error("single.docx"))
        self.assertTrue(stderr.startswith("error: b.docx, stage 3 (theirs): "), stderr)
        self.assertIn("it is a Git LFS pointer, not the document", stderr)
        self.assertIn("error: single.docx: the index holds only stage 2 (ours)", stderr)

    def test_all_skips_a_conflict_between_symlinks(self) -> None:
        if not hasattr(os, "symlink"):
            self.skipTest("no symlinks")
        try:
            os.symlink("base-target", self.repo / "link.docx")
        except OSError:
            self.skipTest("cannot create symlinks here")
        self.git("config", "core.symlinks", "true")
        self.doc("a.docx", FIRST)
        self.commit("base")
        self.git("checkout", "-q", "-b", "feature")
        (self.repo / "link.docx").unlink()
        os.symlink("theirs-target", self.repo / "link.docx")
        self.doc("a.docx", FIRST.replace("shall", "may"))
        self.commit("feature")
        self.git("checkout", "-q", "main")
        (self.repo / "link.docx").unlink()
        os.symlink("ours-target", self.repo / "link.docx")
        self.doc("a.docx", FIRST.replace("30", "60"))
        self.commit("main")
        self.git("merge", "-q", "feature", code=1)
        self.assertIn("\tlink.docx", self.git("ls-files", "-u"))
        note = "note: skipped link.docx: symlinks are not followed\n"
        result = self.pilcrow("review", "--conflict", "--all", code=1)
        self.assertEqual(result.stdout.decode("utf-8"), self.out("a.docx"))
        self.assertEqual(result.stderr.decode("utf-8").replace("\r\n", "\n"), note)
        # With only the links conflicted, nothing is reported and the exit stays 0.
        self.git("checkout", "-q", "--theirs", "--", "a.docx")
        self.git("add", "a.docx")
        result = self.pilcrow("review", "--conflict", "--all", code=0)
        self.assertEqual(result.stdout, b"No conflicted DOCX documents.\n")
        self.assertEqual(result.stderr.decode("utf-8").replace("\r\n", "\n"), note)

    def test_all_with_no_conflicted_documents(self) -> None:
        self.doc("a.docx", FIRST)
        self.commit("base")
        before = self.state()
        self.assertEqual(self.all_out(code=0), "No conflicted DOCX documents.\n")
        self.assertEqual(self.all_out("--format", "markdown", code=0), "No conflicted DOCX documents.\n")
        self.assertEqual(self.state(), before)
        # A merge whose only conflict is outside the scope, or not a DOCX.
        self.merge_several()
        (self.repo / "empty").mkdir()
        self.assertEqual(self.all_out("--root", "empty", code=0), "No conflicted DOCX documents.\n")
        self.git("checkout", "-q", "--ours", "--", "a.docx", "docs/b c.docx")
        self.git("add", "a.docx", "docs/b c.docx")
        self.assertIn(".pilcrow/a.docx.prose.md", self.git("ls-files", "-u"))
        self.assertEqual(self.all_out(code=0), "No conflicted DOCX documents.\n")
        result = self.pilcrow("review", "--conflict", "--all", code=2, cwd=self.outside)
        self.assertEqual(result.stdout, b"")
        self.assertIn(b"error: not a git repository", result.stderr)

    def test_help_shows_the_conflict_all_form(self) -> None:
        result = self.pilcrow("review", "--help", code=0)
        self.assertIn(b"[--root ROOT] --conflict --all", result.stdout)
        self.assertIn(b"every conflicted DOCX within --root", b" ".join(result.stdout.split()))


if __name__ == "__main__":
    unittest.main()
