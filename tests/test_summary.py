"""`python -m pilcrow.summary`: the GitHub Action's opt-in job summary of changed documents.

Run with ``python -m unittest discover -s tests -v`` from the project root.
"""

from __future__ import annotations

import io
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch

from pilcrow import summary

try:
    from .test_cli import (
        COMMENTS_EXT_REL,
        COMMENTS_REL,
        NUMBERING_REL,
        PROJECT,
        R,
        abstract_num,
        code,
        comments_extended,
        comments_part,
        complex_field,
        end,
        level,
        list_item,
        make_docx,
        num,
        numbering,
        paragraph,
        run,
        start,
    )
    from .test_review_all import CLAUSES, STYLES, STYLES_REL
    from .test_textconv import tree
except ImportError:  # discovered with -s tests: the directory itself is on sys.path
    from test_cli import (  # type: ignore[no-redef]
        COMMENTS_EXT_REL,
        COMMENTS_REL,
        NUMBERING_REL,
        PROJECT,
        R,
        abstract_num,
        code,
        comments_extended,
        comments_part,
        complex_field,
        end,
        level,
        list_item,
        make_docx,
        num,
        numbering,
        paragraph,
        run,
        start,
    )
    from test_review_all import CLAUSES, STYLES, STYLES_REL  # type: ignore[no-redef]
    from test_textconv import tree  # type: ignore[no-redef]


def rich(path: Path, word: str) -> None:
    """A DOCX whose prose, comment, tracked change, link, field and list all carry ``word``."""
    body = (paragraph(f"Prose{word} sentence.")
            + f"<w:p>{start('1')}{run(f'Anchor{word} passage.')}{end('1')}</w:p>"
            + f'<w:p><w:ins w:id="7" w:author="Author{word}"><w:r><w:t>Inserted{word}.</w:t></w:r></w:ins></w:p>'
            + f'<w:p><w:hyperlink r:id="link">{run(f"Label{word}")}</w:hyperlink></w:p>'
            + f'<w:p><w:fldSimple w:instr=" Field{word} "><w:r><w:t>Shown{word}</w:t></w:r></w:fldSimple></w:p>'
            + list_item(f"Item{word}", "1"))
    make_docx(path, body,
              extra={"word/comments.xml": comments_part({"1": f"Comment{word} text."}),
                     "word/numbering.xml": numbering(abstract_num("0", level(0, "decimal", f"{word}%1.")),
                                                     num("1", "0"))},
              relationships=COMMENTS_REL + NUMBERING_REL
              + f'<Relationship Id="link" Type="{R}/hyperlink" Target="https://{word.lower()}.example/"'
                ' TargetMode="External"/>')


class SummaryTests(unittest.TestCase):
    def setUp(self) -> None:
        if shutil.which("git") is None:
            self.skipTest("git is not installed")
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-summary-")
        self.addCleanup(self.temp.cleanup)
        base = Path(self.temp.name)
        self.repo = base / "repo"
        self.repo.mkdir()
        self.output = base / "out" / "summary.md"
        self.output.parent.mkdir()
        self.env = {**os.environ, "GIT_CEILING_DIRECTORIES": str(base)}
        self.env["PYTHONPATH"] = os.pathsep.join((str(PROJECT / "src"), self.env.get("PYTHONPATH", "")))
        patcher = patch.dict(os.environ, {"GIT_CEILING_DIRECTORIES": str(base)})
        patcher.start()
        self.addCleanup(patcher.stop)
        # state() lists .git too, so stop the background maintenance and auto-gc that `git commit` can start
        # from creating or deleting files there while it is read (see work_tree() in tests/test_quickstart.py).
        for args in (("init", "-q"), ("config", "user.name", "Pilcrow Test"),
                     ("config", "user.email", "pilcrow@example.invalid"), ("config", "commit.gpgsign", "false"),
                     ("config", "maintenance.auto", "false"), ("config", "gc.auto", "0")):
            self.git(*args)

    def git(self, *args: str, cwd: Path | None = None) -> str:
        result = subprocess.run(["git", *args], cwd=cwd or self.repo, env=self.env, capture_output=True, timeout=60)
        self.assertEqual(result.returncode, 0, result.stderr)
        return result.stdout.decode("utf-8")

    def commit(self, message: str) -> str:
        self.git("add", "-A")
        self.git("commit", "-q", "--allow-empty", "-m", message)
        return self.git("rev-parse", "HEAD").strip()

    def summarize(self, base: str, mode: str = "outline", root: Path | None = None,
                  word_diff: bool = False, renames: bool = True) -> tuple[str, str]:
        """Run the module in-process; return the summary and what it printed (its annotations)."""
        printed = io.StringIO()
        with redirect_stdout(printed):
            code = summary.main([f"--base={base}", f"--root={root or self.repo}", f"--mode={mode}",
                                 *(["--word-diff"] if word_diff else []), *([] if renames else ["--no-renames"]),
                                 f"--output={self.output}"])
        self.assertEqual(code, 0, printed.getvalue())
        return self.output.read_text(encoding="utf-8"), printed.getvalue()

    def state(self) -> tuple[object, ...]:
        status = subprocess.run(["git", "--no-optional-locks", "status", "--porcelain"], cwd=self.repo,
                                env=self.env, capture_output=True, timeout=60).stdout
        return tree(self.repo), status

    def test_full_mode_prints_the_review_markdown_of_each_document(self) -> None:
        make_docx(self.repo / "a.docx", paragraph("The cat sat."))
        make_docx(self.repo / "sub dir" / "b.docx", paragraph("First version."))
        base = self.commit("first")
        make_docx(self.repo / "a.docx", paragraph("The dog sat."))
        make_docx(self.repo / "sub dir" / "b.docx", paragraph("Second version."))
        head = self.commit("second")
        before = self.state()
        text, printed = self.summarize(base, "full")
        self.assertEqual(self.state(), before)
        self.assertEqual(printed, "")
        self.assertIn("**This summary includes document text.**", text)
        self.assertIn(f"from `{base[:7]}` (base) to `{head[:7]}` (head).", text)
        reports = re.split(r"^(?=## Review: )", text, flags=re.MULTILINE)[1:]
        self.assertEqual(len(reports), 2)
        for report, path in zip(reports, ("a.docx", "sub dir/b.docx"), strict=True):
            cli = subprocess.run([sys.executable, "-m", "pilcrow", "review", "--format", "markdown",
                                  "--rev", base, "--rev", "HEAD", path], cwd=self.repo, env=self.env,
                                 capture_output=True, timeout=60)
            self.assertEqual(cli.returncode, 1, cli.stderr)
            heading, body = report.split("\n", 1)
            self.assertEqual(heading, f"## Review: `{base[:7]}:{path}` → `{head[:7]}:{path}`")
            # The same report apart from the labels in the heading.
            self.assertEqual(body.rstrip("\n"), cli.stdout.decode("utf-8").split("\n", 1)[1].rstrip("\n"))
        self.assertIn("-The cat sat.", text)
        self.assertIn("### Prose", text)

    def test_outline_publishes_no_document_text(self) -> None:
        rich(self.repo / "report.docx", "Zebraold")
        base = self.commit("first")
        rich(self.repo / "report.docx", "Zebranew")
        self.commit("second")
        text, _ = self.summarize(base, "outline")
        self.assertNotIn("zebra", text.lower())
        self.assertNotIn("Ada", text)  # comment author
        self.assertIn("- `report.docx` — changed: Prose changed, Comments (", text)
        for title in ("Tracked changes (", "Hyperlinks (", "Fields (", "Lists ("):
            self.assertIn(title, text)
        self.assertNotIn("document text", text)  # no visibility note: outline publishes none
        # The same documents in full mode do publish their text.
        full, _ = self.summarize(base, "full")
        for word in ("ProseZebraold", "CommentZebranew", "InsertedZebranew", "zebranew.example"):
            self.assertIn(word, full)

    def test_a_changed_hyperlink_field_shows_its_new_target(self) -> None:
        # HYPERLINK fields reach the summary through the same report as review (#120).
        def write(target: str) -> None:
            field = complex_field(code(f' HYPERLINK "{target}" '), run("our site"))
            make_docx(self.repo / "links.docx", f"<w:p>{run('Visit ')}{field}</w:p>")

        write("https://old.example/a")
        base = self.commit("first")
        write("https://new.example/b")
        self.commit("retarget")
        outline, _ = self.summarize(base, "outline")
        self.assertIn("- `links.docx` — changed: Hyperlinks (", outline)
        self.assertNotIn("new.example", outline)
        full, _ = self.summarize(base, "full")
        self.assertIn("https://old.example/a → https://new.example/b", full.replace("\\", ""))

    def test_outline_counts_one_comment_change_for_an_edited_parent(self) -> None:
        def thread(parent: str) -> None:
            body = f"<w:p>{start('1')}{start('2')}{run('The cat sat.')}{end('1')}{end('2')}</w:p>"
            make_docx(self.repo / "thread.docx", body,
                      extra={"word/comments.xml": comments_part({"1": parent, "2": "I agree."},
                                                                {"1": "11111111", "2": "22222222"}),
                             "word/commentsExtended.xml": comments_extended(("11111111", None, "0"),
                                                                            ("22222222", "11111111", "0"))},
                      relationships=COMMENTS_REL + COMMENTS_EXT_REL)
        thread("Please clarify.")
        base = self.commit("first")
        thread("Please clarify this.")
        self.commit("second")
        text, _ = self.summarize(base, "outline")
        self.assertIn("- `thread.docx` — changed: Comments (1)\n", text)

    def test_statuses_and_eligibility(self) -> None:
        make_docx(self.repo / "docs" / "kept.docx", paragraph("Same."))
        make_docx(self.repo / "docs" / "gone.docx", paragraph("Going."))
        make_docx(self.repo / "docs" / "same.docx", paragraph("Unchanged text."))
        make_docx(self.repo / "outside.docx", paragraph("Outside the root."))
        base = self.commit("first")
        make_docx(self.repo / "docs" / "kept.docx", paragraph("Changed."))
        (self.repo / "docs" / "gone.docx").unlink()
        make_docx(self.repo / "docs" / "new.docx", paragraph("New."))
        make_docx(self.repo / "docs" / "same.docx", paragraph("Unchanged text."), churn=True)  # bytes differ only
        make_docx(self.repo / "docs" / "~$kept.docx", paragraph("Lock file."))
        make_docx(self.repo / "docs" / ".pilcrow" / "x.docx", paragraph("Output folder."))
        (self.repo / "docs" / "notes.txt").write_text("not a document", encoding="utf-8")
        make_docx(self.repo / "outside.docx", paragraph("Changed outside the root."))
        self.commit("second")
        for mode in ("outline", "full"):
            text, printed = self.summarize(base, mode, root=self.repo / "docs")
            self.assertEqual(printed, "")
            self.assertIn(" in `", text)
            self.assertIn("- `gone.docx` — removed", text)
            self.assertIn("- `new.docx` — added", text)
            for absent in ("~$", ".pilcrow", "notes.txt", "outside"):
                self.assertNotIn(absent, text)
            if mode == "outline":
                self.assertEqual(text.split("\n\n", 2)[2], "\n".join([
                    "- `gone.docx` — removed", "- `kept.docx` — changed: Prose changed",
                    "- `new.docx` — added", "- `same.docx` — no supported changes"]) + "\n")
            else:
                self.assertIn("## Review: ", text)
                self.assertIn("+Changed.", text)
                self.assertIn(":same.docx`\n\nProse: no changes\n\nNo supported prose or review changes detected", text)

    def test_symlinks_are_not_documents(self) -> None:
        make_docx(self.repo / "a.docx", paragraph("Real."))
        make_docx(self.repo / "b.docx", paragraph("Becomes a link."))
        try:
            (self.repo / "link.docx").symlink_to("a.docx")
        except OSError as exc:  # Windows without the symlink privilege
            self.skipTest(f"cannot create a symlink: {exc}")
        self.git("config", "core.symlinks", "true")  # Git for Windows may default to storing links as files
        base = self.commit("first")
        (self.repo / "link.docx").unlink()
        (self.repo / "link.docx").symlink_to("b.docx")  # retargeted: a link on both sides
        (self.repo / "b.docx").unlink()
        (self.repo / "b.docx").symlink_to("a.docx")  # a document replaced by a link
        self.commit("second")
        for mode in ("outline", "full"):
            text, printed = self.summarize(base, mode)
            self.assertEqual(printed, "")
            self.assertTrue(text.endswith("\n\n- `b.docx` — removed\n"), text)
            self.assertNotIn("link.docx", text)

    def test_no_changed_documents(self) -> None:
        make_docx(self.repo / "a.docx", paragraph("Same."))
        base = self.commit("first")
        (self.repo / "readme.txt").write_text("x", encoding="utf-8")
        self.commit("second")
        text, printed = self.summarize(base)
        self.assertTrue(text.endswith("\n\nNo DOCX documents changed.\n"), text)
        self.assertEqual(printed, "")

    def test_unusable_bases_explain_and_warn(self) -> None:
        make_docx(self.repo / "a.docx", paragraph("One."))
        self.commit("first")
        for base, reason in (("", "there is no base revision"), ("0" * 40, "there is no base revision"),
                             ("1234567890abcdef1234567890abcdef12345678", "is not in this checkout"),
                             ("-x", "is not in this checkout")):
            with self.subTest(base=base):
                text, printed = self.summarize(base, "full")
                self.assertIn("No review: ", text)
                self.assertIn(reason, text)
                if "checkout" in reason:
                    self.assertIn("fetch-depth: 0", text)
                self.assertTrue(printed.startswith("::warning::Pilcrow summary: no review: "), printed)
                self.assertEqual(printed.count("\n"), 1)
                self.assertNotIn("## Review", text)

    def test_a_shallow_checkout_suggests_fetching_more_history(self) -> None:
        make_docx(self.repo / "a.docx", paragraph("One."))
        base = self.commit("first")
        make_docx(self.repo / "a.docx", paragraph("Two."))
        self.commit("second")
        clone = Path(self.temp.name) / "clone"
        self.git("clone", "-q", "--depth", "1", self.repo.as_uri(), str(clone))
        text, printed = self.summarize(base, "outline", root=clone)
        self.assertIn("The checkout is shallow.", text)
        self.assertIn("`fetch-depth: 0`", text)
        self.assertIn("::warning::", printed)

    def fork(self) -> tuple[str, str, str]:
        """Main and branch ``pr`` fork at a commit; ``pr`` edits b.docx, then main edits a.docx and adds c.docx.

        Returns (fork, main's tip, pr's tip), with ``pr`` checked out."""
        make_docx(self.repo / "a.docx", paragraph("Alpha one."))
        make_docx(self.repo / "b.docx", paragraph("Bravo one."))
        fork = self.commit("fork")
        main = self.git("symbolic-ref", "--short", "HEAD").strip()
        self.git("checkout", "-q", "-b", "pr")
        make_docx(self.repo / "b.docx", paragraph("Bravo two."))
        pr = self.commit("pr edits b")
        self.git("checkout", "-q", main)
        make_docx(self.repo / "a.docx", paragraph("Alpha two."))
        make_docx(self.repo / "c.docx", paragraph("Charlie."))
        tip = self.commit("main edits a and adds c")
        self.git("checkout", "-q", "pr")
        return fork, tip, pr

    def test_a_pull_request_head_is_compared_from_the_merge_base(self) -> None:
        fork, tip, pr = self.fork()
        before = self.state()
        for mode in ("outline", "full"):
            with self.subTest(mode=mode):
                text, printed = self.summarize(tip, mode)
                self.assertEqual(self.state(), before)
                self.assertEqual(printed, "")
                self.assertIn(f"from `{fork[:7]}` (merge base of `{tip[:7]}` and `HEAD`) to `{pr[:7]}` (head).", text)
                for absent in ("a.docx", "c.docx", "Alpha", "Charlie", "removed"):
                    self.assertNotIn(absent, text)
                if mode == "outline":
                    self.assertTrue(text.endswith("\n\n- `b.docx` — changed: Prose changed\n"), text)
                else:
                    self.assertEqual(text.count("## Review: "), 1)
                    self.assertIn(f"## Review: `{fork[:7]}:b.docx` → `{pr[:7]}:b.docx`", text)
                    self.assertIn("-Bravo one.", text)
                    self.assertIn("+Bravo two.", text)
        # Checked out on main, the pull request's fork point is an ancestor: the usual header, main's own edits.
        self.git("checkout", "-q", "-")
        text, _ = self.summarize(fork, "outline")
        self.assertIn(f"from `{fork[:7]}` (base) to `{tip[:7]}` (head).", text)
        self.assertNotIn("merge base", text)
        self.assertIn("- `a.docx` — changed: Prose changed\n- `c.docx` — added\n", text)

    def test_a_force_pushed_before_is_compared_from_the_merge_base(self) -> None:
        make_docx(self.repo / "a.docx", paragraph("One."))
        make_docx(self.repo / "b.docx", paragraph("Kept."))
        parent = self.commit("first")
        make_docx(self.repo / "a.docx", paragraph("Two."))
        replaced = self.commit("pushed, then force-pushed away")
        self.git("reset", "-q", "--hard", parent)
        make_docx(self.repo / "b.docx", paragraph("Rewritten."))
        head = self.commit("the new push")
        before = self.state()
        for mode in ("outline", "full"):
            with self.subTest(mode=mode):
                text, printed = self.summarize(replaced, mode)
                self.assertEqual(self.state(), before)
                self.assertEqual(printed, "")
                self.assertIn(f"from `{parent[:7]}` (merge base of `{replaced[:7]}` and `HEAD`) to `{head[:7]}` (head).",
                              text)
                self.assertNotIn("a.docx", text)
                self.assertIn("b.docx", text)
                if mode == "full":
                    self.assertIn(f"## Review: `{parent[:7]}:b.docx` → `{head[:7]}:b.docx`", text)
                    self.assertIn("-Kept.", text)

    def test_unrelated_histories_explain_and_warn(self) -> None:
        make_docx(self.repo / "a.docx", paragraph("One."))
        other = self.commit("first")
        self.git("checkout", "-q", "--orphan", "unrelated")
        make_docx(self.repo / "a.docx", paragraph("Two."))
        self.commit("a separate history")
        before = self.state()
        for mode in ("outline", "full"):
            with self.subTest(mode=mode):
                text, printed = self.summarize(other, mode)
                self.assertEqual(self.state(), before)
                self.assertTrue(text.startswith(f"{summary.TITLE}\n\nNo review: "), text)
                self.assertIn("have no common ancestor", text)
                self.assertIn("unrelated histories", text)
                self.assertNotIn("fetch-depth", text)
                self.assertNotIn("## Review", text)
                self.assertTrue(printed.startswith("::warning::Pilcrow summary: no review: "), printed)
                self.assertEqual(printed.count("\n"), 1)

    def test_a_shallow_checkout_that_misses_the_merge_base_suggests_fetching_more(self) -> None:
        _, tip, _ = self.fork()
        clone = Path(self.temp.name) / "clone"
        self.git("clone", "-q", "--depth", "1", "--no-single-branch", "--branch", "pr", self.repo.as_uri(), str(clone))
        before = tree(clone)
        text, printed = self.summarize(tip, "full", root=clone)
        self.assertEqual(tree(clone), before)
        self.assertIn("No review: ", text)
        self.assertIn("have no common ancestor", text)
        self.assertIn("The checkout is shallow", text)
        self.assertIn("`fetch-depth: 0`", text)
        self.assertNotIn("## Review", text)
        self.assertIn("::warning::", printed)

    def test_outside_a_repository(self) -> None:
        outside = Path(self.temp.name) / "plain"
        outside.mkdir()
        text, printed = self.summarize("HEAD~1", root=outside)
        self.assertIn("No review: ", text)
        self.assertIn("::warning::", printed)

    def test_one_unreadable_document_does_not_stop_the_others(self) -> None:
        (self.repo / "bad.docx").write_bytes(b"not a zip")
        make_docx(self.repo / "good.docx", paragraph("Before."))
        base = self.commit("first")
        (self.repo / "bad.docx").write_bytes(b"still not a zip")
        make_docx(self.repo / "good.docx", paragraph("After."))
        self.commit("second")
        for mode in ("outline", "full"):
            text, printed = self.summarize(base, mode)
            if mode == "outline":  # the reason can quote package contents: only the warning has it
                self.assertIn("- `bad.docx` — could not be read\n", text)
            else:
                self.assertIn("- `bad.docx` — could not be read: ", text)
            self.assertTrue(printed.startswith("::warning::Pilcrow could not read bad.docx: "), printed)
            self.assertIn("good.docx", text)
            self.assertIn("Prose changed" if mode == "outline" else "+After.", text)

    def test_a_nested_repository_does_not_hide_a_listed_document(self) -> None:
        make_docx(self.repo / "sub" / "a.docx", paragraph("Before."))
        base = self.commit("first")
        make_docx(self.repo / "sub" / "a.docx", paragraph("After."))
        self.commit("second")
        self.git("init", "-q", cwd=self.repo / "sub")  # a repository appears on the listed path later
        text, printed = self.summarize(base)
        self.assertIn("- `sub/a.docx` — changed: Prose changed\n", text)
        self.assertEqual(printed, "")

    def test_an_unexpected_error_is_reported_like_a_read_error(self) -> None:
        make_docx(self.repo / "a.docx", paragraph("One."))
        make_docx(self.repo / "b.docx", paragraph("One."))
        base = self.commit("first")
        make_docx(self.repo / "a.docx", paragraph("Two."))
        make_docx(self.repo / "b.docx", paragraph("Two."))
        self.commit("second")
        real = summary.build

        def flaky(old: object, new: object, marks: bool = False) -> object:
            if flaky.calls == 0:  # type: ignore[attr-defined]
                flaky.calls = 1  # type: ignore[attr-defined]
                raise KeyError("boom")
            return real(old, new, marks)  # type: ignore[arg-type]
        flaky.calls = 0  # type: ignore[attr-defined]
        with patch.object(summary, "build", flaky):
            text, printed = self.summarize(base, "outline")
        self.assertIn("- `a.docx` — could not be read\n", text)
        self.assertIn("::warning::Pilcrow could not read a.docx: 'boom'", printed)
        self.assertIn("- `b.docx` — changed: Prose changed", text)

    @unittest.skipUnless(sys.platform.startswith("linux"), "needs a file system that accepts non-UTF-8 names")
    def test_a_non_utf8_file_name(self) -> None:
        name = os.fsdecode(b"bad\xff name.docx")
        make_docx(self.repo / name, paragraph("One."))
        base = self.commit("first")
        make_docx(self.repo / name, paragraph("Two."))
        self.commit("second")
        for mode in ("outline", "full"):
            text, _ = self.summarize(base, mode)
            self.assertIn("bad\\xff name.docx", text)
            self.assertIn("Prose changed" if mode == "outline" else "+Two.", text)

    def test_a_non_ascii_name_with_a_narrow_console_encoding(self) -> None:
        name = "café 😀.docx"
        (self.repo / name).write_bytes(b"not a zip")
        base = self.commit("first")
        (self.repo / name).write_bytes(b"still not a zip")
        self.commit("second")
        env = {**self.env, "PYTHONIOENCODING": "cp1252"}
        result = subprocess.run([sys.executable, "-m", "pilcrow.summary", f"--base={base}", "--root=.", "--mode=full",
                                 f"--output={self.output}"], cwd=self.repo, env=env, capture_output=True, timeout=60)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn(b"::warning::Pilcrow could not read caf\xe9 \\U0001f600.docx: ", result.stdout)
        self.assertIn(f"- `{name}` — could not be read: ", self.output.read_text(encoding="utf-8"))

    def test_a_size_limit_omits_later_reports(self) -> None:
        for name in "abcd":
            make_docx(self.repo / f"{name}.docx", paragraph(f"Old {name}."))
        base = self.commit("first")
        for name in "abcd":
            make_docx(self.repo / f"{name}.docx", paragraph(f"New {name}. " + "Long text. " * 50))
        self.commit("second")
        full, _ = self.summarize(base, "full")
        one = len(re.split(r"^(?=## Review: )", full, flags=re.MULTILINE)[1].encode("utf-8"))
        header = len(full.encode("utf-8").split(b"## Review: ", 1)[0])
        with patch.object(summary, "BUDGET", header + 2 * one + 10):
            text, printed = self.summarize(base, "full")
        self.assertLessEqual(len(text.encode("utf-8")), header + 2 * one + 10 + 200)
        self.assertEqual(text.count("## Review: "), 2)
        self.assertIn("- `c.docx` — report omitted: summary size limit", text)
        self.assertIn("- `d.docx` — report omitted: summary size limit", text)
        self.assertIn("::warning::Pilcrow summary: some reports were omitted", printed)
        # Past the hard limit even the omitted documents stop being listed one by one.
        with patch.object(summary, "BUDGET", header + one + 10), patch.object(summary, "LIMIT", header + one + 60):
            text, _ = self.summarize(base, "full")
        self.assertEqual(text.count("## Review: "), 1)
        self.assertIn("more changed documents not listed: summary size limit", text)
        self.assertNotIn("d.docx", text)

    def edited(self) -> str:
        """Commit two documents, then edit them: one sentence edit that pairs up, and replacements that do not.

        Returns the first commit's ID."""
        make_docx(self.repo / "a.docx", paragraph("The supplier shall deliver the goods within 30 days.")
                  + paragraph("Payment is due on receipt."))
        make_docx(self.repo / "b.docx", paragraph("Alpha bravo charlie.") + paragraph("Kept line.")
                  + paragraph("One sentence here."))
        base = self.commit("first")
        make_docx(self.repo / "a.docx", paragraph("The supplier may deliver the goods within 60 days.")
                  + paragraph("Payment is due on receipt."))
        # Under half the words match in the first; one line becomes two in the second.
        make_docx(self.repo / "b.docx", paragraph("Zulu yankee xray.") + paragraph("Kept line.")
                  + paragraph("One sentence there.") + paragraph("And another one."))
        self.commit("second")
        return base

    def test_word_diff_marks_full_reports_as_review_word_diff_does(self) -> None:
        base = self.edited()
        before = self.state()
        text, printed = self.summarize(base, "full", word_diff=True)
        self.assertEqual(self.state(), before)
        self.assertEqual(printed, "")
        self.assertIn("**This summary includes document text.**", text)  # marks publish no new text
        reports = re.split(r"^(?=## Review: )", text, flags=re.MULTILINE)[1:]
        self.assertEqual(len(reports), 2)
        for report, path in zip(reports, ("a.docx", "b.docx"), strict=True):
            cli = subprocess.run([sys.executable, "-m", "pilcrow", "review", "--format", "markdown", "--word-diff",
                                  "--rev", base, "--rev", "HEAD", path], cwd=self.repo, env=self.env,
                                 capture_output=True, timeout=60)
            self.assertEqual(cli.returncode, 1, cli.stderr)
            # The same report apart from the labels in the heading.
            self.assertEqual(report.split("\n", 1)[1].rstrip("\n"),
                             cli.stdout.decode("utf-8").split("\n", 1)[1].rstrip("\n"))
        prose = reports[0].split("```diff\n", 1)[1].split("\n```", 1)[0]
        self.assertIn("\n~ The supplier [-shall-]{+may+} deliver the goods within [-30-]{+60+} days.\n", prose)
        self.assertNotIn("-The supplier", prose)
        self.assertNotIn("+The supplier", prose)
        # Replacements that do not pair up keep whole lines.
        for line in ("-Alpha bravo charlie.", "+Zulu yankee xray.", "-One sentence here.", "+One sentence there.",
                     "+And another one."):
            self.assertIn(f"\n{line}\n", reports[1])
        self.assertNotIn("\n~ ", reports[1])

    def test_without_word_diff_the_summary_is_unchanged(self) -> None:
        base = self.edited()
        plain, _ = self.summarize(base, "full")
        marked, _ = self.summarize(base, "full", word_diff=True)
        self.assertNotEqual(plain, marked)
        self.assertNotIn("\n~ ", plain)
        self.assertIn("\n-The supplier shall deliver the goods within 30 days.\n"
                      "+The supplier may deliver the goods within 60 days.\n", plain)
        # Only the prose diff block differs.
        def outside(text: str) -> str:
            return re.sub(r"```diff\n.*?\n```", "", text, flags=re.DOTALL)
        self.assertEqual(outside(plain), outside(marked))
        for path in ("a.docx", "b.docx"):  # unmarked reports match `pilcrow review` without the flag
            cli = subprocess.run([sys.executable, "-m", "pilcrow", "review", "--format", "markdown",
                                  "--rev", base, "--rev", "HEAD", path], cwd=self.repo, env=self.env,
                                 capture_output=True, timeout=60)
            self.assertIn(cli.stdout.decode("utf-8").split("\n", 1)[1].rstrip("\n"), plain)
        # outline ignores the flag and still publishes no document text.
        outline, _ = self.summarize(base, "outline")
        self.assertEqual(self.summarize(base, "outline", word_diff=True)[0], outline)
        self.assertTrue(outline.endswith("\n\n- `a.docx` — changed: Prose changed\n"
                                         "- `b.docx` — changed: Prose changed\n"), outline)
        for word in ("supplier", "Alpha", "Zulu", "sentence", "[-", "{+"):
            self.assertNotIn(word, outline)

    def test_a_size_limit_applies_to_marked_reports(self) -> None:
        for name in "abcd":
            make_docx(self.repo / f"{name}.docx", paragraph(f"Old {name} " + "long text " * 50 + "end."))
        base = self.commit("first")
        for name in "abcd":
            make_docx(self.repo / f"{name}.docx", paragraph(f"New {name} " + "long text " * 50 + "end."))
        self.commit("second")
        full, _ = self.summarize(base, "full", word_diff=True)
        self.assertEqual(full.count("\n~ [-Old-]{+New+} "), 4)
        one = len(re.split(r"^(?=## Review: )", full, flags=re.MULTILINE)[1].encode("utf-8"))
        header = len(full.encode("utf-8").split(b"## Review: ", 1)[0])
        budget = header + 2 * one + 10
        with patch.object(summary, "BUDGET", budget):
            text, printed = self.summarize(base, "full", word_diff=True)
        self.assertLessEqual(len(text.encode("utf-8")), budget + 200)
        self.assertLess(len(text.encode("utf-8")), 1 << 20)
        self.assertEqual(text.count("## Review: "), 2)
        self.assertEqual(text.count("[-Old-]{+New+}"), 2)
        self.assertIn("- `c.docx` — report omitted: summary size limit", text)
        self.assertIn("- `d.docx` — report omitted: summary size limit", text)
        self.assertIn("::warning::Pilcrow summary: some reports were omitted", printed)
        # Marks count at their real size: one ~ line is shorter than whole - and + lines, so the same
        # budget holds fewer unmarked reports.
        plain, _ = self.summarize(base, "full")
        unmarked = len(re.split(r"^(?=## Review: )", plain, flags=re.MULTILINE)[1].encode("utf-8"))
        self.assertGreater(unmarked, one + 10)
        with patch.object(summary, "BUDGET", budget):
            self.assertEqual(self.summarize(base, "full")[0].count("## Review: "), 1)

    def test_an_invisible_change_is_explained_in_full_and_counted_in_outline(self) -> None:
        """Issue #137: the summary uses the same report, so a zero-width space edit is named."""
        make_docx(self.repo / "a.docx", paragraph("The café opened in 2020. It serves coffee."))
        base = self.commit("first")
        make_docx(self.repo / "a.docx", paragraph("The café opened in 2020. It serves cof\u200bfee."))
        self.commit("second")
        section = "### Invisible changes\n\n- `~` line 2\\: zero-width space (U+200B) added\n\n"
        full, _ = self.summarize(base, "full")
        self.assertIn("\n-It serves coffee.\n+It serves cof\u200bfee.\n```\n\n" + section, full)
        marked, _ = self.summarize(base, "full", word_diff=True)
        self.assertIn("\n~ It serves [-coffee-]{+cof⟨U+200B⟩fee+}.\n```\n\n" + section, marked)
        outline, _ = self.summarize(base, "outline")
        self.assertIn("- `a.docx` — changed: Prose changed, Invisible changes (1)\n", outline)

    def test_invisible_edits_beside_added_paragraphs_and_in_moved_prose_are_counted(self) -> None:
        """Issue #151: entries found beside an added paragraph or inside moved prose count in outline."""
        moved = [f"Moved paragraph {k} talks about bananas." for k in range(3)]
        rest = [f"Paragraph {k} stays put." for k in range(6)]
        make_docx(self.repo / "a.docx", "".join(map(paragraph, ["Alpha sentence here.", *moved, *rest])))
        base = self.commit("first")
        edited = [moved[0], moved[1].replace(" bananas", "\u200b bananas"), moved[2]]
        make_docx(self.repo / "a.docx", "".join(map(paragraph, ["Alpha sentence\u00ad here.", "A brand new paragraph.",
                                                                *rest, *edited])))
        self.commit("second")
        full, _ = self.summarize(base, "full")
        self.assertIn("### Invisible changes\n\n- `~` line 1\\: soft hyphen (U+00AD) added\n"
                      "- `~` line 19\\: zero-width space (U+200B) added\n\n", full)
        outline, _ = self.summarize(base, "outline")
        self.assertIn("- `a.docx` — changed: Prose changed, Moved prose (1), Invisible changes (2)\n", outline)

    def test_moved_prose_is_shown_in_full_and_counted_in_outline(self) -> None:
        """Issue #145: a moved paragraph is a Moved prose block; outline counts blocks, without text."""
        moved = "The moved paragraph opens here. It closes here."
        rest = [f"Paragraph {k} stays put. It has a second sentence {k}." for k in range(3)]
        make_docx(self.repo / "a.docx", "".join(map(paragraph, [moved, *rest])))
        base = self.commit("first")
        make_docx(self.repo / "a.docx", "".join(map(paragraph, [*rest, moved.replace(" It", " It gained this. It")])))
        self.commit("second")
        full, _ = self.summarize(base, "full")
        self.assertIn("\n\n### Moved prose\n\n- `~` old lines 1–2 → new lines 10–12, 1 line changed\\:\n"
                      "  ```diff\n  + It gained this.\n  ```\n\n", full)
        outline, _ = self.summarize(base, "outline")
        self.assertIn("- `a.docx` — changed: Prose changed, Moved prose (1)\n", outline)
        self.assertNotIn("moved paragraph", outline)
        self.assertNotIn("gained", outline)

    def test_paths_are_code_spans(self) -> None:
        make_docx(self.repo / "a`b _c_.docx", paragraph("One."))
        base = self.commit("first")
        make_docx(self.repo / "a`b _c_.docx", paragraph("Two."))
        self.commit("second")
        text, _ = self.summarize(base)
        self.assertIn("- ``a`b _c_.docx`` — changed", text)

    def test_runs_as_a_module(self) -> None:
        make_docx(self.repo / "a.docx", paragraph("One."))
        base = self.commit("first")
        make_docx(self.repo / "a.docx", paragraph("Two."))
        self.commit("second")
        command = [sys.executable, "-m", "pilcrow.summary", "--base", base, "--root", ".", "--output", str(self.output)]
        result = subprocess.run([*command, "--mode", "outline"], cwd=self.repo, env=self.env,
                                capture_output=True, timeout=60)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(result.stdout, b"")
        text = self.output.read_text(encoding="utf-8")
        self.assertIn("Changed DOCX documents from ", text)
        self.assertNotIn(" in `.`", text)
        self.assertIn("- `a.docx` — changed: Prose changed", text)
        result = subprocess.run([*command, "--mode", "Full"], cwd=self.repo, env=self.env,
                                capture_output=True, timeout=60)
        self.assertEqual(result.returncode, 2)

    # Removed and added documents paired as `pilcrow review --rev … --all` pairs them (#160).

    def doc(self, path: str, *sentences: str) -> None:
        make_docx(self.repo / path, "".join(paragraph(s) for s in sentences))

    def listed(self, text: str) -> str:
        """The summary after its header: the outline list, or the full reports."""
        return text.split("\n\n", 3 if "**This summary includes document text.**" in text else 2)[-1]

    def test_a_renamed_and_edited_document_is_compared_as_a_likely_rename(self) -> None:
        self.doc("a.docx", *CLAUSES)
        base = self.commit("first")
        self.git("mv", "a.docx", "a v2.docx")
        self.doc("a v2.docx", *CLAUSES[:3], "This agreement is governed by the laws of Scotland.")
        head = self.commit("rename and edit")
        likely = "removed and added; compared as a likely rename"
        text, printed = self.summarize(base, "outline")
        self.assertEqual(printed, "")
        self.assertEqual(self.listed(text), f"- `a v2.docx` — {likely} of `a.docx` (3 of 5 distinct body lines shared)"
                                            ": Prose changed\n")
        for clause in ("supplier", "England", "Scotland"):
            self.assertNotIn(clause, text)
        self.assertEqual(self.summarize(base, "outline", word_diff=True)[0], text)
        # Full: the report `pilcrow review --rev … --all --format markdown` prints for the same two sides.
        for word_diff in (False, True):
            with self.subTest(word_diff=word_diff):
                text, printed = self.summarize(base, "full", word_diff=word_diff)
                self.assertEqual(printed, "")
                cli = subprocess.run([sys.executable, "-m", "pilcrow", "review", "--format", "markdown",
                                      "--rev", base[:7], "--rev", head[:7], "--all",
                                      *(["--word-diff"] if word_diff else [])],
                                     cwd=self.repo, env=self.env, capture_output=True, timeout=60)
                self.assertEqual(cli.returncode, 1, cli.stderr)
                self.assertEqual(self.listed(text), cli.stdout.decode("utf-8"))
                self.assertTrue(self.listed(text).startswith(
                    f"## Review: `{base[:7]}:a.docx` → `{head[:7]}:a v2.docx` ({likely}: 3 of 5 distinct body lines "
                    "shared)\n\n"), text)
                self.assertIn("Scotland", text)
                self.assertNotIn("removed\n", text)
        # --no-renames (tests only) lists both, as before.
        text, _ = self.summarize(base, "outline", renames=False)
        self.assertEqual(self.listed(text), "- `a v2.docx` — added\n- `a.docx` — removed\n")

    def test_an_identical_rename_names_both_paths_without_a_report(self) -> None:
        self.doc("old.docx", *CLAUSES)
        base = self.commit("first")
        self.git("mv", "old.docx", "new.docx")
        self.commit("rename")
        for mode in ("outline", "full"):
            text, printed = self.summarize(base, mode)
            self.assertEqual(printed, "")
            self.assertEqual(self.listed(text), "- `new.docx` — renamed from `old.docx` (identical file)\n")
        # Re-saved while renamed: the bytes differ, the prose does not.
        (self.repo / "new.docx").unlink()
        make_docx(self.repo / "newer.docx", "".join(paragraph(c) for c in CLAUSES), churn=True)
        self.commit("re-save")
        text, _ = self.summarize(base, "outline")
        self.assertEqual(self.listed(text), "- `newer.docx` — removed and added; compared as a likely rename of "
                                            "`old.docx` (4 of 4 distinct body lines shared): no supported changes\n")

    def test_documents_from_one_template_stay_added_and_removed(self) -> None:
        make_docx(self.repo / "old.docx", paragraph("Agreement") + "".join(paragraph(c) for c in CLAUSES),
                  extra={"word/styles.xml": STYLES}, relationships=STYLES_REL)
        base = self.commit("first")
        (self.repo / "old.docx").unlink()
        make_docx(self.repo / "new.docx", paragraph("Agreement") + "".join(paragraph(c) for c in (
            "The tenant shall pay rent monthly in advance.", "The landlord shall keep the roof in repair.",
            "Pets are not allowed without written consent.")), extra={"word/styles.xml": STYLES},
            relationships=STYLES_REL)
        self.commit("second")
        for mode in ("outline", "full"):
            text, printed = self.summarize(base, mode)
            self.assertEqual(printed, "")
            self.assertEqual(self.listed(text), ("\n\n" if mode == "full" else "\n").join(
                ["- `new.docx` — added", "- `old.docx` — removed"]) + "\n")

    def test_an_unreadable_candidate_stays_added_or_removed_with_a_warning(self) -> None:
        self.doc("a.docx", *CLAUSES)
        base = self.commit("first")
        (self.repo / "a.docx").unlink()
        # A Git LFS pointer committed under a DOCX name.
        (self.repo / "b.docx").write_text("version https://git-lfs.github.com/spec/v1\n"
                                          f"oid sha256:{'0' * 64}\nsize 12345\n", encoding="utf-8")
        self.commit("second")
        for mode in ("outline", "full"):
            text, printed = self.summarize(base, mode)
            self.assertEqual(self.listed(text), ("\n\n" if mode == "full" else "\n").join(
                ["- `a.docx` — removed", "- `b.docx` — added"]) + "\n")
            (warning,) = printed.splitlines()
            self.assertTrue(warning.startswith("::warning::Pilcrow could not read b.docx to compare it as a likely "
                                               "rename: "), warning)
        # An unreadable document on the removed side.
        head = self.commit("pointer")
        (self.repo / "b.docx").unlink()
        self.doc("c.docx", *CLAUSES)
        self.commit("third")
        text, printed = self.summarize(head, "outline")
        self.assertEqual(self.listed(text), "- `b.docx` — removed\n- `c.docx` — added\n")
        (warning,) = printed.splitlines()
        self.assertTrue(warning.startswith("::warning::Pilcrow could not read b.docx to compare it as a likely "
                                           "rename: "), warning)

    def test_a_failed_pair_comparison_is_reported_like_a_read_error(self) -> None:
        self.doc("a.docx", *CLAUSES)
        base = self.commit("first")
        self.git("mv", "a.docx", "b.docx")
        self.doc("b.docx", *CLAUSES[1:], "A new last clause.")
        self.commit("second")
        with patch.object(summary, "build", side_effect=KeyError("boom")):
            text, printed = self.summarize(base, "outline")
        self.assertEqual(self.listed(text), "- `b.docx` — removed and added; compared as a likely rename of `a.docx` "
                                            "(3 of 5 distinct body lines shared): could not be compared\n")
        self.assertEqual(printed, "::warning::Pilcrow could not compare a.docx with b.docx: 'boom'\n")
        with patch.object(summary, "build", side_effect=KeyError("boom")):
            text, _ = self.summarize(base, "full")
        self.assertEqual(self.listed(text), "- `b.docx` — removed and added; compared as a likely rename of `a.docx` "
                                            "(3 of 5 distinct body lines shared): 'boom'\n")

    def test_a_pair_under_a_root_is_named_by_its_path_in_the_root(self) -> None:
        (self.repo / "sub").mkdir()
        self.doc("sub/a.docx", *CLAUSES)
        base = self.commit("first")
        self.git("mv", "sub/a.docx", "sub/b.docx")
        self.doc("sub/b.docx", *CLAUSES[1:], "A new last clause.")
        self.doc("other.docx", "Outside the root.")
        head = self.commit("second")
        text, _ = self.summarize(base, "outline", root=self.repo / "sub")
        self.assertEqual(self.listed(text), "- `b.docx` — removed and added; compared as a likely rename of `a.docx` "
                                            "(3 of 5 distinct body lines shared): Prose changed\n")
        text, _ = self.summarize(base, "full", root=self.repo / "sub")
        self.assertTrue(self.listed(text).startswith(
            f"## Review: `{base[:7]}:a.docx` → `{head[:7]}:b.docx` (removed and added; compared as a likely rename: "
            "3 of 5 distinct body lines shared)\n\n"), text)

    def test_a_size_limit_counts_a_pair_as_one_entry_named_by_its_added_path(self) -> None:
        for name in "abm":
            self.doc(f"{name}.docx", f"Old {name}.")
        self.doc("c.docx", *CLAUSES)
        base = self.commit("first")
        for name in "abm":
            self.doc(f"{name}.docx", f"New {name}. " + "Long text. " * 50)
        (self.repo / "c.docx").unlink()
        self.doc("x.docx", *CLAUSES[1:], "A new last clause.")
        self.commit("second")
        # Entries in order: a, b, m, then the pair at x; c is not listed on its own.
        full, _ = self.summarize(base, "full")
        self.assertEqual(full.count("## Review: "), 4)
        self.assertNotIn("— removed", full)
        one = len(re.split(r"^(?=## Review: )", full, flags=re.MULTILINE)[1].encode("utf-8"))
        header = len(full.encode("utf-8").split(b"## Review: ", 1)[0])
        with patch.object(summary, "BUDGET", header + 2 * one + 10):
            text, _ = self.summarize(base, "full")
        self.assertEqual(text.count("## Review: "), 2)
        self.assertTrue(text.endswith("- `m.docx` — report omitted: summary size limit\n\n"
                                      "- `x.docx` — report omitted: summary size limit\n"), text)
        self.assertNotIn("c.docx", text)
        # Past the hard limit, the count counts entries: m and the pair, not three listing rows.
        with patch.object(summary, "BUDGET", header + one + 10), patch.object(summary, "LIMIT", header + one + 60):
            text, _ = self.summarize(base, "full")
        self.assertEqual(text.count("## Review: "), 1)
        self.assertTrue(text.endswith("- `b.docx` — report omitted: summary size limit\n\n"
                                      "- 2 more changed documents not listed: summary size limit\n"), text)


class ActionManifestTests(unittest.TestCase):
    def test_summary_is_opt_in_and_runs_after_a_failed_check(self) -> None:
        text = (PROJECT / "action.yml").read_text(encoding="utf-8")
        self.assertRegex(text, r"\n  summary:\n(    .*\n)*?    default: \"none\"\n")
        self.assertIn("default: ${{ github.event.pull_request.base.sha || github.event.before }}", text)
        steps = text.split("\n    - ")
        (step,) = [s for s in steps if "pilcrow.summary" in s]
        self.assertIn("if: always() && steps.install.outcome == 'success' && inputs.summary != 'none'"
                      " && inputs.summary != ''", step)
        self.assertLess(text.index("name: Check companions"), text.index("pilcrow.summary"))
        self.assertIn("value: ${{ steps.summary.outputs.file }}", text)

    def test_word_diff_is_opt_in(self) -> None:
        text = (PROJECT / "action.yml").read_text(encoding="utf-8")
        self.assertRegex(text, r"\n  word-diff:\n(    .*\n)*?    default: \"false\"\n")
        self.assertIn("PILCROW_WORD_DIFF: ${{ inputs.word-diff }}", text)

    @unittest.skipIf(sys.platform == "win32" or shutil.which("bash") is None, "needs a POSIX bash")
    def test_the_summary_step_validates_word_diff(self) -> None:
        """Run the summary step's script with a stand-in Python that records its arguments."""
        text = (PROJECT / "action.yml").read_text(encoding="utf-8")
        (step,) = [s for s in text.split("\n    - ") if "pilcrow.summary" in s]
        script = "\n".join(line[8:] for line in step.split("      run: |\n", 1)[1].splitlines()) + "\n"
        with tempfile.TemporaryDirectory(prefix="pilcrow-step-") as name:
            temp = Path(name)
            stub = temp / "python"
            stub.write_text('#!/bin/sh\nprintf \'%s\\n\' "$@" > "$ARGS_FILE"\n'
                            'for a; do case "$a" in --output=*) echo report > "${a#--output=}" ;; esac; done\n',
                            encoding="utf-8")
            stub.chmod(0o755)

            def step_run(mode: str, word_diff: str) -> tuple[int, str, list[str]]:
                args = temp / "args"
                args.unlink(missing_ok=True)
                env = {**os.environ, "PILCROW_PYTHON": str(stub), "PILCROW_ROOT": ".", "PILCROW_BASE": "abc",
                       "PILCROW_MODE": mode, "PILCROW_WORD_DIFF": word_diff, "ARGS_FILE": str(args),
                       "RUNNER_TEMP": name, "GITHUB_STEP_SUMMARY": str(temp / "summary"),
                       "GITHUB_OUTPUT": str(temp / "output")}
                result = subprocess.run(["bash", "-e", "-o", "pipefail", "-c", script], env=env,
                                        capture_output=True, timeout=60)
                called = args.read_text(encoding="utf-8").splitlines() if args.exists() else []
                return result.returncode, result.stdout.decode("utf-8"), called

            for value, expected in (("false", False), ("", False), ("False", False), ("true", True),
                                    ("TRUE", True)):
                with self.subTest(word_diff=value):
                    code, out, called = step_run("full", value)
                    self.assertEqual((code, out), (0, ""))
                    self.assertEqual(called[:3], ["-m", "pilcrow.summary", "--base=abc"])
                    self.assertEqual("--word-diff" in called, expected)
            for value in ("maybe", "yes", "1"):
                with self.subTest(word_diff=value):
                    code, out, called = step_run("full", value)
                    self.assertEqual(code, 2)
                    self.assertEqual(out, f"::error::word-diff must be true or false, not '{value}'\n")
                    self.assertEqual(called, [])
            code, out, called = step_run("sometimes", "true")  # an invalid summary value, for comparison
            self.assertEqual((code, called), (2, []))
            self.assertTrue(out.startswith("::error::summary must be"), out)


if __name__ == "__main__":
    unittest.main()
