"""`pilcrow review`: a read-only, plain-language report of what changed between two DOCX files.

Run with ``python -m unittest discover -s tests -v`` from the project root.
"""

from __future__ import annotations

import os
import random
import re
import shutil
import subprocess
import sys
import tempfile
import time
import unittest
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

from pilcrow.extract import Extraction
from pilcrow.review import build

try:
    from .test_cli import (
        COMMENTS_EXT_REL,
        COMMENTS_REL,
        LISTNUM_CLAUSE,
        NUMBERING_REL,
        OBJECT_BODY,
        OBJECT_RELS,
        PROJECT,
        R,
        abstract_num,
        alt_chunk,
        anchored,
        caption_docx,
        chapter_docx,
        chart,
        chart_parts,
        checkbox,
        claim,
        clause_docx,
        code,
        comments_extended,
        comments_part,
        complex_field,
        crossed_chart,
        described_picture,
        dropdown,
        end,
        energy,
        equation,
        image_rel,
        level,
        list_item,
        make_docx,
        marked,
        noted_docx,
        num,
        numbering,
        object_parts,
        ole_object,
        outline,
        paragraph,
        picture,
        quarterly,
        rel,
        ruby,
        run,
        short_hash,
        smartart,
        start,
        symbol,
        vml_wordart,
        volatile_docx,
    )
    from .test_cli import W as W_NS
    from .test_textconv import tree
except ImportError:  # discovered with -s tests: the directory itself is on sys.path
    from test_cli import (  # type: ignore[no-redef]
        COMMENTS_EXT_REL,
        COMMENTS_REL,
        LISTNUM_CLAUSE,
        NUMBERING_REL,
        OBJECT_BODY,
        OBJECT_RELS,
        PROJECT,
        R,
        abstract_num,
        alt_chunk,
        anchored,
        caption_docx,
        chapter_docx,
        chart,
        chart_parts,
        checkbox,
        claim,
        clause_docx,
        code,
        comments_extended,
        comments_part,
        complex_field,
        crossed_chart,
        described_picture,
        dropdown,
        end,
        energy,
        equation,
        image_rel,
        level,
        list_item,
        make_docx,
        marked,
        noted_docx,
        num,
        numbering,
        object_parts,
        ole_object,
        outline,
        paragraph,
        picture,
        quarterly,
        rel,
        ruby,
        run,
        short_hash,
        smartart,
        start,
        symbol,
        vml_wordart,
        volatile_docx,
    )
    from test_cli import W as W_NS  # type: ignore[no-redef]
    from test_textconv import tree  # type: ignore[no-redef]

CAVEAT = "No supported prose or review changes detected (not a complete document comparison)."
MARKERS = {"- ", "~ ", "+ "}


def assert_same_report(test: unittest.TestCase, text: str, markdown: str) -> None:
    """Check that a Markdown report says what the text report says, block for block.

    The header becomes a heading, the prose diff sits unchanged in a fenced diff block,
    and each metadata section is a subheading with one bullet per text line, its
    -/~/+ marker in a code span.
    """
    blocks = text.rstrip("\n").split("\n\n")
    header = blocks.pop(0)
    old, new = header.removeprefix("Review: ").split(" → ")
    md = markdown.rstrip("\n").split("\n\n")
    test.assertEqual(md.pop(0), f"## Review: `{old}` → `{new}`")
    prose = blocks.pop(0)
    if prose == "Prose: no changes":
        test.assertEqual(md.pop(0), prose)
    else:
        # Unified diff lines are never empty (a blank context line is " "), so the
        # diff and its fence are one block, like the text's "Prose:" block.
        test.assertEqual(md.pop(0), "### Prose")
        fenced = md.pop(0).split("\n")
        fence = fenced[-1]
        test.assertEqual(set(fence), {"`"})
        test.assertGreaterEqual(len(fence), 3)
        test.assertGreater(len(fence), max((len(run) for run in re.findall("`+", prose)), default=0))
        test.assertEqual(fenced, [f"{fence}diff", *prose.split("\n")[1:], fence])
    test.assertEqual(md.pop(), blocks.pop())  # the closing caveat has nothing to escape
    for block in blocks:
        first, *lines = block.split("\n")
        if lines:
            title = first.removesuffix(":")
        else:  # a one-line section such as "Metadata: key changed"
            title, inline = first.split(": ", 1)
            lines = [inline]
        test.assertEqual(md.pop(0), f"### {title}")
        bullets = md.pop(0).split("\n")
        if title == "Moved prose":
            # A moved block's changed lines, indented under it in text, are a fenced diff in its list item.
            lines, bullets = nested(test, lines, bullets)
        test.assertEqual(len(bullets), len(lines), block)
        for line, item in zip(lines, bullets, strict=True):
            prefix = f"- `{line[0]}` " if line[:2] in MARKERS else "- "
            test.assertTrue(item.startswith(prefix), item)
    test.assertEqual(md, [])


def nested(test: unittest.TestCase, lines: list[str], bullets: list[str]) -> tuple[list[str], list[str]]:
    """Check that each text line's indented lines are the fenced diff under its Markdown list item,
    and return the lines and list items without them."""
    def grouped(rows: list[str]) -> list[tuple[str, list[str]]]:
        groups: list[tuple[str, list[str]]] = []
        for row in rows:
            if row.startswith("  "):
                groups[-1][1].append(row)
            else:
                groups.append((row, []))
        return groups
    text_items, md_items = grouped(lines), grouped(bullets)
    test.assertEqual(len(text_items), len(md_items))
    for (_, under), (_, fenced) in zip(text_items, md_items, strict=True):
        if not under:
            test.assertEqual(fenced, [])
            continue
        fence = fenced[-1].strip()
        test.assertEqual(set(fence), {"`"})
        test.assertGreater(len(fence), max([2, *(len(run) for row in under for run in re.findall("`+", row))]))
        test.assertEqual(fenced, [f"  {fence}diff", *under, f"  {fence}"])
    return [line for line, _ in text_items], [item for item, _ in md_items]


class ReviewTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-review-")
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.old = self.root / "old.docx"
        self.new = self.root / "new.docx"
        self.env = {**os.environ}
        self.env["PYTHONPATH"] = os.pathsep.join((str(PROJECT / "src"), self.env.get("PYTHONPATH", "")))

    def pilcrow(self, *args: str | Path, code: int = 0, cwd: Path | None = None) -> subprocess.CompletedProcess[bytes]:
        result = subprocess.run(
            [sys.executable, "-m", "pilcrow", *(str(arg) for arg in args)],
            cwd=cwd or self.root, env=self.env, capture_output=True, timeout=30,
        )
        self.assertEqual(result.returncode, code, f"args={args!r}\nstdout={result.stdout!r}\nstderr={result.stderr!r}")
        return result

    def review(self, code: int = 1) -> str:
        """Review old.docx -> new.docx by relative name and return the report.

        Every review is also printed as Markdown, which must reach the same verdict
        and say the same things (see ``assert_same_report``).
        """
        result = self.pilcrow("review", "old.docx", "new.docx", code=code)
        self.assertEqual(result.stderr, b"")
        report = result.stdout.decode("utf-8")
        self.assertTrue(report.startswith("Review: old.docx → new.docx\n\n"), report)
        markdown = self.pilcrow("review", "--format", "markdown", "old.docx", "new.docx", code=code)
        self.assertEqual(markdown.stderr, b"")
        assert_same_report(self, report, markdown.stdout.decode("utf-8"))
        return report

    def section(self, report: str, title: str) -> list[str]:
        """The lines of one metadata section, without its title."""
        blocks = report.split("\n\n")
        block = next((b for b in blocks if b.startswith(title + ":")), None)
        self.assertIsNotNone(block, f"no {title} section in:\n{report}")
        assert block is not None
        return block.split("\n")[1:]

    # Prose and the no-change caveat

    def test_identical_documents_and_ignored_churn_report_no_changes(self) -> None:
        body = paragraph("A sentence. Another sentence.")
        make_docx(self.old, body)
        make_docx(self.new, body)
        report = self.review(code=0)
        self.assertEqual(report, f"Review: old.docx → new.docx\n\nProse: no changes\n\n{CAVEAT}\n")
        # Word save churn (part order, timestamps, docProps) is already ignored by extraction.
        make_docx(self.new, body, churn=True)
        self.assertNotEqual(self.old.read_bytes(), self.new.read_bytes())
        self.assertEqual(self.review(code=0), report)

    def test_a_sentence_edit_is_a_unified_diff(self) -> None:
        make_docx(self.old, paragraph("Opening sentence. The cat sat on the mat. Closing sentence."))
        make_docx(self.new, paragraph("Opening sentence. The dog sat on the mat. Closing sentence."))
        report = self.review()
        prose = self.section(report, "Prose")
        self.assertEqual(prose[:2], ["--- OLD", "+++ NEW"])
        self.assertIn("-The cat sat on the mat.", prose)
        self.assertIn("+The dog sat on the mat.", prose)
        self.assertIn(" Opening sentence.", prose)
        self.assertNotIn(CAVEAT, report)
        self.assertIn("not a complete document comparison", report)

    def test_a_very_large_prose_change_is_cut_at_the_cap(self) -> None:
        make_docx(self.old, "".join(paragraph(f"Old sentence {n}.") for n in range(1500)))
        make_docx(self.new, "".join(paragraph(f"New sentence {n}.") for n in range(1500)))
        prose = self.section(self.review(), "Prose")
        # Paragraphs are separated by blank lines: 6001 diff lines in all, 2000 shown.
        self.assertEqual(len(prose), 2001)
        self.assertEqual(prose[-1], "… 4001 more diff lines omitted")

    # Footnotes and endnotes

    def test_renumbered_notes_are_no_change(self) -> None:
        # LibreOffice renumbers Word's separators -1/0 and notes 1, 2 to 0/1 and 2, 3 on save.
        for path, first in ((self.old, -1), (self.new, 0)):
            ids = [str(first + 2), str(first + 3)]
            noted_docx(path, claim("First claim.", ids[0]) + claim("Second claim.", ids[1], kind="endnote"),
                       [(ids[0], "Smith 2020.")], [(ids[1], "Jones 2021.")], first=first)
        self.assertEqual(self.review(code=0), f"Review: old.docx → new.docx\n\nProse: no changes\n\n{CAVEAT}\n")

    def test_a_new_early_footnote_adds_only_its_sentence_and_block(self) -> None:
        noted_docx(self.old, claim("First claim.", "1") + claim("Second claim.", "2"),
                   [("1", "Smith 2020."), ("2", "Jones 2021.")])
        noted_docx(self.new, claim("New claim.", "1") + claim("First claim.", "2") + claim("Second claim.", "3"),
                   [("1", "New early note."), ("2", "Smith 2020."), ("3", "Jones 2021.")])
        prose = self.section(self.review(), "Prose")
        changed = [line for line in prose[2:] if not line.startswith((" ", "@@"))]
        self.assertEqual(changed, ["+New claim.[^footnote]", "+", "+[Footnote]", "+", "+New early note.", "+",
                                   "+[/Footnote]", "+"])
        for kept in ("First claim.[^footnote]", "Smith 2020.", "Second claim.[^footnote]", "Jones 2021."):
            self.assertNotIn("-" + kept, prose)

    def test_editing_a_note_changes_only_its_block(self) -> None:
        body = claim("First claim.", "1") + claim("Second claim.", "2")
        noted_docx(self.old, body, [("1", "Smith 2020."), ("2", "Jones 2021.")])
        noted_docx(self.new, body, [("1", "Smith 2020."), ("2", "Jones 2022.")])
        prose = self.section(self.review(), "Prose")
        self.assertEqual([line for line in prose[2:] if not line.startswith((" ", "@@"))],
                         ["-Jones 2021.", "+Jones 2022."])

    # Comments

    def threaded(self, path: Path, comments: dict[str, str], para_ids: dict[str, str],
                 *entries: tuple[str, str | None, str | None], body: str | None = None) -> None:
        if body is None:
            body = "".join(f"<w:p>{start(c)}{run(f'Passage {n}.')}{end(c)}</w:p>" for n, c in enumerate(comments))
        make_docx(path, body,
                  extra={"word/comments.xml": comments_part(comments, para_ids),
                         "word/commentsExtended.xml": comments_extended(*entries)},
                  relationships=COMMENTS_REL + COMMENTS_EXT_REL)

    def test_resolving_and_reopening_a_comment(self) -> None:
        comments, ids = {"1": "First.", "2": "Second."}, {"1": "11111111", "2": "22222222"}
        self.threaded(self.old, comments, ids, ("11111111", None, "0"), ("22222222", None, "0"))
        self.threaded(self.new, comments, ids, ("11111111", None, "1"), ("22222222", None, "0"))
        report = self.review()
        self.assertIn("Prose: no changes", report)
        self.assertEqual(self.section(report, "Comments"),
                         ['~ resolved comment by Ada on "Passage 0.": "First."'])
        self.threaded(self.old, comments, ids, ("11111111", None, "1"), ("22222222", None, "0"))
        self.threaded(self.new, comments, ids, ("11111111", None, "0"), ("22222222", None, "0"))
        self.assertEqual(self.section(self.review(), "Comments"),
                         ['~ reopened comment by Ada on "Passage 0.": "First."'])

    def test_indistinguishable_comments_never_claim_resolved_or_reopened(self) -> None:
        # Same author, text and anchor: the metadata cannot say which one Word resolved.
        body = "".join(f"<w:p>{start(c)}{run('Same passage.')}{end(c)}</w:p>" for c in ("1", "2"))
        comments, ids = {"1": "Same note.", "2": "Same note."}, {"1": "11111111", "2": "22222222"}
        self.threaded(self.old, comments, ids, ("11111111", None, "0"), ("22222222", None, "0"), body=body)
        self.threaded(self.new, comments, ids, ("11111111", None, "1"), ("22222222", None, "0"), body=body)
        lines = self.section(self.review(), "Comments")
        self.assertFalse([line for line in lines if line.startswith("~")], lines)
        self.assertFalse([line for line in lines if "resolved comment" in line or "reopened" in line], lines)
        self.assertTrue(lines, lines)
        for line in lines:
            self.assertTrue(line.startswith(("- removed comment", "+ added comment")), lines)

    def test_unknown_resolved_state_is_never_claimed(self) -> None:
        comments, ids = {"1": "First."}, {"1": "11111111"}
        # No w15:done in OLD, so the old state is unknown, not "open".
        self.threaded(self.old, comments, ids, ("99999999", None, None))
        self.threaded(self.new, comments, ids, ("11111111", None, "1"))
        lines = self.section(self.review(), "Comments")
        self.assertEqual(lines, ['- removed comment by Ada on "Passage 0.": "First."',
                                 '+ added comment by Ada on "Passage 0.": "First." (resolved)'])

    def test_reply_moved_range_and_edited_text_are_described(self) -> None:
        comments, ids = {"1": "First.", "2": "Second."}, {"1": "11111111", "2": "22222222"}
        self.threaded(self.old, comments, ids, ("11111111", None, "0"), ("22222222", None, "0"))
        replied = {**comments, "3": "A reply."}
        self.threaded(self.new, replied, {**ids, "3": "33333333"},
                      ("11111111", None, "0"), ("22222222", None, "0"), ("33333333", "11111111", "0"))
        self.assertEqual(self.section(self.review(), "Comments"),
                         ['+ added reply by Ada to Ada\'s comment "First." on "Passage 0.": "A reply." (open)'])

        def ranged(path: Path, before: str, anchored: str, after: str, text: str = "Note.") -> None:
            make_docx(path, f"<w:p>{run(before)}{start('1')}{run(anchored)}{end('1')}{run(after)}</w:p>",
                      extra={"word/comments.xml": comments_part({"1": text})}, relationships=COMMENTS_REL)
        ranged(self.old, "The ", "first sentence.", " The second sentence.")
        ranged(self.new, "The first sentence. The ", "second sentence.", "")
        report = self.review()
        self.assertIn("Prose: no changes", report)
        self.assertEqual(self.section(report, "Comments"),
                         ['~ re-anchored comment by Ada on "first sentence.": "Note." → now on "second sentence."'])
        ranged(self.new, "The ", "first sentence.", " The second sentence.", text="Please clarify.")
        self.assertEqual(self.section(self.review(), "Comments"),
                         ['~ edited text of comment by Ada on "first sentence.": "Note." → "Please clarify."'])

    def test_inserting_an_earlier_comment_does_not_rewrite_later_replies(self) -> None:
        def body(comments: dict[str, str]) -> str:
            return "".join(f"<w:p>{start(c)}{run(f'Passage {c}.')}{end(c)}</w:p>" for c in comments)
        comments, ids = {"1": "First.", "2": "Reply."}, {"1": "11111111", "2": "22222222"}
        self.threaded(self.old, comments, ids, ("11111111", None, "0"), ("22222222", "11111111", "0"),
                      body=body(comments))
        # A new comment before the thread shifts the reply's raw reply_to position from 0 to 1.
        comments, ids = {"0": "Earlier.", **comments}, {"0": "00000000", **ids}
        self.threaded(self.new, comments, ids, ("00000000", None, "0"), ("11111111", None, "0"),
                      ("22222222", "11111111", "0"), body=body(comments))
        self.assertEqual(self.section(self.review(), "Comments"),
                         ['+ added comment by Ada on "Passage 0.": "Earlier." (open)'])

    def test_moving_a_reply_between_look_alike_parents_is_reported(self) -> None:
        def write(path: Path, parent: str, other: str, same_anchor: bool) -> None:
            comments = {"1": "Same.", "2": "Same.", "3": "Reply.", "4": other}
            ids = {"1": "11111111", "2": "22222222", "3": "33333333", "4": "44444444"}
            body = "".join(f"<w:p>{start(c)}{run('Same passage.' if same_anchor and c in '12' else f'Passage {c}.')}"
                           f"{end(c)}</w:p>" for c in comments)
            self.threaded(path, comments, ids, ("11111111", None, "0"), ("22222222", None, "0"),
                          ("33333333", parent, "0"), ("44444444", None, "0"), body=body)
        # Parents with the same author and text but different anchors; another comment also changes.
        write(self.old, "11111111", "Other.", same_anchor=False)
        write(self.new, "22222222", "Other, edited.", same_anchor=False)
        lines = self.section(self.review(), "Comments")
        self.assertIn('- removed reply by Ada to Ada\'s comment "Same." on "Passage 1.": "Reply." (open)', lines)
        self.assertIn('+ added reply by Ada to Ada\'s comment "Same." on "Passage 2.": "Reply." (open)', lines)
        self.assertIn('~ edited text of comment by Ada on "Passage 4.": "Other." → "Other, edited."', lines)
        # Parents the metadata cannot tell apart at all: their position tells the replies apart.
        write(self.old, "11111111", "Other.", same_anchor=True)
        write(self.new, "22222222", "Other, edited.", same_anchor=True)
        lines = self.section(self.review(), "Comments")
        self.assertIn('- removed reply by Ada to Ada\'s comment "Same." on "Same passage." (comment 1): "Reply." (open)', lines)
        self.assertIn('+ added reply by Ada to Ada\'s comment "Same." on "Same passage." (comment 2): "Reply." (open)', lines)

    def thread(self, path: Path, parent: str = "Please clarify.", passage: str = "The cat sat.",
               reply: str = "I agree.", done: str = "0", nested: str | None = None) -> None:
        """Ada's comment 1 and her reply 2 (and, with ``nested``, a reply 3 to that reply), on one passage."""
        comments, ids = {"1": parent, "2": reply}, {"1": "11111111", "2": "22222222"}
        entries = [("11111111", None, done), ("22222222", "11111111", done)]
        opened, closed = start("1") + start("2"), end("1") + end("2")
        if nested is not None:
            comments["3"], ids["3"] = nested, "33333333"
            entries.append(("33333333", "22222222", done))
            opened, closed = opened + start("3"), closed + end("3")
        self.threaded(path, comments, ids, *entries, body=f"<w:p>{opened}{run(passage)}{closed}</w:p>")

    def test_editing_a_parent_does_not_rewrite_its_replies(self) -> None:
        self.thread(self.old)
        self.thread(self.new, parent="Please clarify this.")
        report = self.review()
        self.assertIn("Prose: no changes", report)
        self.assertEqual(self.section(report, "Comments"),
                         ['~ edited text of comment by Ada on "The cat sat.": "Please clarify." → "Please clarify this."'])
        # A reply that changed too is worded as an edit, describing its new parent.
        self.thread(self.new, parent="Please clarify this.", reply="I agree, mostly.")
        self.assertEqual(self.section(self.review(), "Comments"), [
            '~ edited text of comment by Ada on "The cat sat.": "Please clarify." → "Please clarify this."',
            '~ edited text of reply by Ada to Ada\'s comment "Please clarify this." on "The cat sat.":'
            ' "I agree." → "I agree, mostly."',
        ])

    def test_editing_a_commented_sentence_re_anchors_the_thread(self) -> None:
        self.thread(self.old)
        self.thread(self.new, passage="The dog sat.")
        lines = self.section(self.review(), "Comments")
        self.assertEqual(lines, [
            '~ re-anchored comment by Ada on "The cat sat.": "Please clarify." → now on "The dog sat."',
            '~ re-anchored reply by Ada to Ada\'s comment "Please clarify." on "The dog sat.": "I agree."'
            ' → now on "The dog sat."',
        ])

    def test_resolving_a_parent_says_nothing_about_its_replies(self) -> None:
        comments, ids = {"1": "Please clarify.", "2": "I agree."}, {"1": "11111111", "2": "22222222"}
        body = f"<w:p>{start('1')}{start('2')}{run('The cat sat.')}{end('1')}{end('2')}</w:p>"
        self.threaded(self.old, comments, ids, ("11111111", None, "0"), ("22222222", "11111111", "0"), body=body)
        self.threaded(self.new, comments, ids, ("11111111", None, "1"), ("22222222", "11111111", "0"), body=body)
        self.assertEqual(self.section(self.review(), "Comments"),
                         ['~ resolved comment by Ada on "The cat sat.": "Please clarify."'])

    def test_removing_a_parent_removes_its_replies(self) -> None:
        self.thread(self.old)
        make_docx(self.new, paragraph("The cat sat."))
        self.assertEqual(self.section(self.review(), "Comments"), [
            '- removed comment by Ada on "The cat sat.": "Please clarify." (open)',
            '- removed reply by Ada to Ada\'s comment "Please clarify." on "The cat sat.": "I agree." (open)',
        ])
        # And the other way round: a new thread is added, parent and reply.
        make_docx(self.old, paragraph("The cat sat."))
        self.thread(self.new)
        self.assertEqual(self.section(self.review(), "Comments"), [
            '+ added comment by Ada on "The cat sat.": "Please clarify." (open)',
            '+ added reply by Ada to Ada\'s comment "Please clarify." on "The cat sat.": "I agree." (open)',
        ])

    def test_replies_to_replies_follow_their_edited_parents(self) -> None:
        self.thread(self.old, nested="Me too.")
        self.thread(self.new, parent="Please clarify this.", reply="I agree, mostly.", nested="Me too.")
        self.assertEqual(self.section(self.review(), "Comments"), [
            '~ edited text of comment by Ada on "The cat sat.": "Please clarify." → "Please clarify this."',
            '~ edited text of reply by Ada to Ada\'s comment "Please clarify this." on "The cat sat.":'
            ' "I agree." → "I agree, mostly."',
        ])

    def test_a_reply_whose_parent_is_not_paired_is_removed_and_added(self) -> None:
        # Two parents change at once: neither can be worded as an edit, so neither can their replies.
        def write(path: Path, first: str, second: str) -> None:
            comments = {"1": first, "2": second, "3": "Reply."}
            ids = {"1": "11111111", "2": "22222222", "3": "33333333"}
            body = "".join(f"<w:p>{start(c)}{run('Same passage.')}{end(c)}</w:p>" for c in "12") + \
                f"<w:p>{start('3')}{run('Passage 3.')}{end('3')}</w:p>"
            self.threaded(path, comments, ids, ("11111111", None, "0"), ("22222222", None, "0"),
                          ("33333333", "11111111", "0"), body=body)
        write(self.old, "Same.", "Same.")
        write(self.new, "Changed.", "Changed.")
        lines = self.section(self.review(), "Comments")
        self.assertIn('- removed reply by Ada to Ada\'s comment "Same." on "Same passage." (comment 1): "Reply." (open)',
                      lines)
        self.assertIn('+ added reply by Ada to Ada\'s comment "Changed." on "Same passage." (comment 1): "Reply." (open)',
                      lines)

    def test_editing_a_parent_with_identical_replies_does_not_rewrite_them(self) -> None:
        def write(path: Path, parent: str) -> None:
            comments = {"1": parent, "2": "Agreed.", "3": "Agreed."}
            ids = {"1": "11111111", "2": "22222222", "3": "33333333"}
            body = f"<w:p>{start('1')}{start('2')}{start('3')}{run('The cat sat.')}{end('1')}{end('2')}{end('3')}</w:p>"
            self.threaded(path, comments, ids, ("11111111", None, "0"), ("22222222", "11111111", "0"),
                          ("33333333", "11111111", "0"), body=body)
        write(self.old, "Please clarify.")
        write(self.new, "Please clarify this.")
        self.assertEqual(self.section(self.review(), "Comments"),
                         ['~ edited text of comment by Ada on "The cat sat.": "Please clarify." → "Please clarify this."'])

    def test_a_nested_reply_whose_parent_is_not_paired_is_removed_and_added(self) -> None:
        # When the root comment is replaced (text and resolved both change, so not paired), its
        # reply is removed and added, and a nested reply under that reply is removed and added too
        # (neither silently kept when unchanged nor reported as edited through its parent's raw identity).
        ids = {"1": "11111111", "2": "22222222", "3": "33333333"}
        body = f"<w:p>{start('1')}{start('2')}{start('3')}{run('The cat sat.')}{end('1')}{end('2')}{end('3')}</w:p>"
        for new_nested in ("Deep.", "Deep, edited."):
            with self.subTest(new_nested=new_nested):
                self.threaded(self.old, {"1": "Old root.", "2": "Middle.", "3": "Deep."}, ids,
                              ("11111111", None, "0"), ("22222222", "11111111", "0"), ("33333333", "22222222", "0"),
                              body=body)
                self.threaded(self.new, {"1": "New root.", "2": "Middle.", "3": new_nested}, ids,
                              ("11111111", None, "1"), ("22222222", "11111111", "0"), ("33333333", "22222222", "0"),
                              body=body)
                lines = self.section(self.review(), "Comments")
                self.assertIn('- removed reply by Ada to Ada\'s comment "Middle." on "The cat sat.": "Deep." (open)', lines)
                self.assertIn(f'+ added reply by Ada to Ada\'s comment "Middle." on "The cat sat.": "{new_nested}" (open)',
                              lines)
                self.assertFalse([line for line in lines if line.startswith("~")], lines)

    def test_a_reply_to_cycle_ends(self) -> None:
        # Malformed: each comment names the other as its parent, so neither has a paired parent.
        comments, ids = {"1": "First.", "2": "Second."}, {"1": "11111111", "2": "22222222"}
        self.threaded(self.old, comments, ids, ("11111111", "22222222", "0"), ("22222222", "11111111", "0"))
        self.threaded(self.new, {"1": "First, edited.", "2": "Second."}, ids,
                      ("11111111", "22222222", "0"), ("22222222", "11111111", "0"))
        lines = self.section(self.review(), "Comments")
        self.assertIn('- removed reply by Ada to Ada\'s comment "Second." on "Passage 1.": "First." (open)', lines)
        self.assertIn('+ added reply by Ada to Ada\'s comment "Second." on "Passage 1.": "First, edited." (open)', lines)
        self.assertFalse([line for line in lines if line.startswith("~")], lines)

    def test_long_comment_text_is_shortened(self) -> None:
        long = "word " * 40
        make_docx(self.old, paragraph("Body."))
        make_docx(self.new, f"<w:p>{start('1')}{run('Body.')}{end('1')}</w:p>",
                  extra={"word/comments.xml": comments_part({"1": long})}, relationships=COMMENTS_REL)
        (line,) = self.section(self.review(), "Comments")
        quoted = line.split(": ", 1)[1]
        self.assertEqual(len(quoted), 82)  # 80 characters and two quotes
        self.assertTrue(quoted.endswith('…"'), quoted)

    # Other review metadata

    def test_tracked_insertion_by_a_new_author(self) -> None:
        make_docx(self.old, paragraph("Unchanged."))
        make_docx(self.new, paragraph("Unchanged.")
                  + '<w:p><w:ins w:id="1" w:author="Ben"><w:r><w:t>Inserted words.</w:t></w:r></w:ins></w:p>')
        report = self.review()
        self.assertIn("+Inserted words.", self.section(report, "Prose"))
        self.assertEqual(self.section(report, "Tracked changes"),
                         ['+ added tracked insertion by Ben: "Inserted words."'])

    def test_a_tracked_row_deletion_is_listed(self) -> None:
        def table(second: str) -> str:
            return f"<w:tbl><w:tr><w:tc>{paragraph('A')}</w:tc></w:tr>{second}</w:tbl>"

        make_docx(self.old, table(f"<w:tr><w:tc>{paragraph('B')}</w:tc></w:tr>"))
        make_docx(self.new, table('<w:tr><w:trPr><w:del w:id="1" w:author="Rev"/></w:trPr><w:tc><w:p>'
                                  '<w:del w:id="2" w:author="Rev"><w:r><w:delText>B</w:delText></w:r></w:del>'
                                  "</w:p></w:tc></w:tr>"))
        report = self.review()
        self.assertIn("\n-| B |\n", report)
        self.assertEqual(self.section(report, "Tracked changes"), ['+ added tracked deletion by Rev: "B"'])

    def test_hyperlink_target_change(self) -> None:
        body = '<w:p><w:hyperlink r:id="link"><w:r><w:t>Visible label</w:t></w:r></w:hyperlink></w:p>'
        for path, target in ((self.old, "https://example.invalid/first"), (self.new, "https://example.invalid/second")):
            make_docx(path, body, relationships=f'<Relationship Id="link" Type="{R}/hyperlink" Target="{target}" TargetMode="External"/>')
        report = self.review()
        self.assertIn("Prose: no changes", report)
        self.assertEqual(self.section(report, "Hyperlinks"),
                         ['~ link "Visible label": https://example.invalid/first → https://example.invalid/second'])

    def test_hyperlink_field_target_change(self) -> None:
        # The #120 reproduction: a complex HYPERLINK field and a w:fldSimple one change target.
        def body(target: str, simple: str) -> str:
            instr = escape(simple, {'"': "&quot;"})
            return (f'<w:p>{run("Visit ")}{complex_field(code(target), run("our site"))}{run(".")}</w:p>'
                    f'<w:p><w:fldSimple w:instr="{instr}">{run("docs")}</w:fldSimple></w:p>')

        make_docx(self.old, body(' HYPERLINK "https://example.invalid/a" ', ' HYPERLINK "https://example.invalid/docs" '))
        make_docx(self.new, body(' HYPERLINK "https://example.invalid/b" \\l "top" ',
                                 ' HYPERLINK "https://example.invalid/manual" '))
        report = self.review()
        self.assertIn("Prose: no changes", report)
        self.assertEqual(self.section(report, "Hyperlinks"), [
            '~ link "our site": https://example.invalid/a → https://example.invalid/b#top',
            '~ link "docs": https://example.invalid/docs → https://example.invalid/manual',
        ])
        self.assertEqual(self.section(report, "Fields"), [
            "~ field 1 (HYPERLINK) in word/document.xml: instruction changed",
            "~ field 2 (HYPERLINK) in word/document.xml: instruction changed",
        ])

    def test_hyperlink_field_label_change(self) -> None:
        for path, label in ((self.old, "our site"), (self.new, "our new site")):
            make_docx(path, f'<w:p>{run("Visit ")}{complex_field(code(" HYPERLINK https://example.invalid/a "), run(label))}</w:p>')
        report = self.review()
        self.assertIn("\n-Visit our site\n+Visit our new site\n", report)
        self.assertEqual(self.section(report, "Hyperlinks"),
                         ['~ link → https://example.invalid/a: label "our site" → "our new site"'])
        self.assertNotIn("Fields:", report)

    def write_forms(self, old: str, new: str) -> None:
        for path, field in ((self.old, old), (self.new, new)):
            make_docx(path, f"<w:p>{run('Sublet: ')}{field}</w:p>")

    def test_ticking_a_form_checkbox(self) -> None:
        self.write_forms(checkbox("0"), checkbox("1"))
        report = self.review()
        # The box's state is prose, so the answer changes the line it sits on, too.
        self.assertIn("\n-Sublet: \u2610\n+Sublet: \u2612\n", report)
        marked = self.pilcrow("review", "--word-diff", "old.docx", "new.docx", code=1).stdout.decode("utf-8")
        self.assertIn("\n~ Sublet: [-\u2610-]{+\u2612+}\n", marked)
        self.assertEqual(self.section(report, "Fields"),
                         ['~ field 1 (FORMCHECKBOX) in word/document.xml: unchecked → checked'])
        self.write_forms(checkbox(None, "1"), checkbox(None, "0"))
        self.assertEqual(self.section(self.review(), "Fields"),
                         ['~ field 1 (FORMCHECKBOX) in word/document.xml: checked → unchecked'])

    def test_choosing_another_dropdown_entry(self) -> None:
        self.write_forms(dropdown("Yes", "No", result="0"), dropdown("Yes", "No", result="1"))
        report = self.review()
        self.assertIn("\n-Sublet: Yes\n+Sublet: No\n", report)
        marked = self.pilcrow("review", "--word-diff", "old.docx", "new.docx", code=1).stdout.decode("utf-8")
        self.assertIn("\n~ Sublet: [-Yes-]{+No+}\n", marked)
        self.assertEqual(self.section(report, "Fields"),
                         ['~ field 1 (FORMDROPDOWN) in word/document.xml: "Yes" → "No"'])
        self.write_forms(dropdown("Yes", "No", result="1"), dropdown("Yes", "No", "Maybe", result="1"))
        report = self.review()
        # The entry list is not prose: with the same selection, only the Fields line moves.
        self.assertIn("Prose: no changes", report)
        self.assertEqual(self.section(report, "Fields"),
                         ['~ field 1 (FORMDROPDOWN) in word/document.xml: entries changed'])
        self.write_forms(dropdown("Yes", "No", result="0"), dropdown("No", "Yes", result="0"))
        self.assertEqual(self.section(self.review(), "Fields"),
                         ['~ field 1 (FORMDROPDOWN) in word/document.xml: entries changed; "Yes" → "No"'])
        self.write_forms(dropdown("Yes", "No", result="1"), dropdown("Yes", "No", result="7"))
        self.assertEqual(self.section(self.review(), "Fields"),
                         ['~ field 1 (FORMDROPDOWN) in word/document.xml: "No" → (no entry selected)'])

    def test_unnamed_and_renamed_form_fields(self) -> None:
        self.write_forms(checkbox("0", name=None), checkbox("1", name=None))
        self.assertEqual(self.section(self.review(), "Fields"),
                         ["~ field 1 (FORMCHECKBOX) in word/document.xml: unchecked → checked"])
        # A form field's name is not compared (#184): renaming one alone is no change, and a
        # renamed field whose state changed is worded as a state change.
        self.write_forms(checkbox("1"), checkbox("1", name="Other"))
        report = self.review(code=0)
        self.assertIn("Prose: no changes", report)
        self.assertNotIn("Fields:", report)
        self.write_forms(checkbox("0"), checkbox("1", name="Other"))
        self.assertEqual(self.section(self.review(), "Fields"),
                         ["~ field 1 (FORMCHECKBOX) in word/document.xml: unchecked → checked"])
        # A field that changed kind is still removed and added.
        self.write_forms(checkbox("1"), dropdown("Yes", result="0"))
        self.assertEqual(self.section(self.review(), "Fields"), [
            "- removed field 1 (FORMCHECKBOX) in word/document.xml: checked",
            '+ added field 1 (FORMDROPDOWN) in word/document.xml: "Yes"'])

    def test_form_fields_named_as_libreoffice_names_them_review_clean(self) -> None:
        # LibreOffice names every unnamed form field ("Bookmark", "Bookmark Copy 1") and renames
        # duplicates ("Onay7 Copy 1") on save; Word allows both (#184).
        def form(*names: str | None) -> str:
            boxes = [checkbox(state, name=name) for state, name in zip(("0", "1", "1", "0"), names, strict=True)]
            return "".join(f"<w:p>{run(f'Item {i}: ')}{box}</w:p>" for i, box in enumerate(boxes, 1))

        make_docx(self.old, form(None, "Onay7", "Onay7", None) + f"<w:p>{dropdown('Yes', 'No', result='1', name=None)}</w:p>")
        make_docx(self.new, form("Bookmark", "Onay7", "Onay7 Copy 1", "Bookmark Copy 1")
                  + f"<w:p>{dropdown('Yes', 'No', result='1', name='Bookmark Copy 2')}</w:p>")
        report = self.review(code=0)
        self.assertIn("Prose: no changes", report)
        self.assertNotIn("Fields:", report)

    def test_companion_form_names_from_older_releases_are_not_compared(self) -> None:
        # Companions written before #184 record a form field's name; a review against one
        # reports no field change when only the name differs.
        def field(form: dict[str, Any]) -> dict[str, Any]:
            return {"command": "FORMCHECKBOX", "sha256": "0" * 64, "part": "word/document.xml", "form": form}

        prose = "Sublet: \u2610\n"
        named = Extraction(prose, {"fields": [field({"type": "checkbox", "name": "Check1", "checked": False})]})
        unnamed = Extraction(prose, {"fields": [field({"type": "checkbox", "checked": False})]})
        report = build(named, unnamed)
        self.assertFalse(report.changed)
        self.assertEqual(report.sections, [])
        ticked = Extraction(prose, {"fields": [field({"type": "checkbox", "checked": True})]})
        self.assertEqual([(s.title, s.lines) for s in build(named, ticked).sections],
                         [("Fields", ["~ field 1 (FORMCHECKBOX) in word/document.xml: unchecked → checked"])])

    def test_markdown_escapes_form_field_entries(self) -> None:
        # The name would need escaping too; it is not shown at all (#184).
        self.write_forms(dropdown("*Yes*", "[No](x)", result="0", name="<b>|"),
                         dropdown("*Yes*", "[No](x)", result="1", name="<b>|"))
        self.assertEqual(self.section(self.review(), "Fields"),
                         ['~ field 1 (FORMDROPDOWN) in word/document.xml: "*Yes*" → "[No](x)"'])
        self.assertIn('- `~` field 1 (FORMDROPDOWN) in word/document.xml\\: '
                      '"\\*Yes\\*" → "\\[No\\](x)"\n', self.markdown())

    def test_image_swap(self) -> None:
        for path, data in ((self.old, "first picture"), (self.new, "second picture")):
            make_docx(path, anchored("Figure:", picture("rId5")), extra={"word/media/image1.png": data},
                      relationships=image_rel("rId5", "media/image1.png"))
        report = self.review()
        # The picture's line shows its new hash (#132).
        self.assertEqual(self.section(report, "Prose"), ["--- OLD", "+++ NEW", "@@ -1 +1 @@",
                                                         f"-Figure:[Image {short_hash('first picture')}]",
                                                         f"+Figure:[Image {short_hash('second picture')}]"])
        self.assertEqual(self.section(report, "Images"), ["~ image 1 (word/document.xml) replaced"])

    def test_an_image_with_embedded_and_linked_copies(self) -> None:
        # Word can keep an embedded copy (r:embed) and an external link (r:link) for one image.
        both = picture("rId5").replace('r:embed="rId5"', 'r:embed="rId5" r:link="rId6"')

        def write(path: Path, data: str, target: str) -> None:
            make_docx(path, anchored("Figure:", both), extra={"word/media/image1.png": data},
                      relationships=image_rel("rId5", "media/image1.png") + image_rel("rId6", target, external=True))
        write(self.old, "first picture", "https://example.invalid/a.png")
        write(self.new, "second picture", "https://example.invalid/a.png")
        self.assertEqual(self.section(self.review(), "Images"), ["~ image 1 (word/document.xml) replaced"])
        write(self.new, "first picture", "https://example.invalid/b.png")
        self.assertEqual(self.section(self.review(), "Images"),
                         ["~ image 1 (word/document.xml) link changed: https://example.invalid/a.png → https://example.invalid/b.png"])
        write(self.new, "second picture", "https://example.invalid/b.png")
        self.assertEqual(self.section(self.review(), "Images"),
                         ["~ image 1 (word/document.xml) replaced; link changed: https://example.invalid/a.png → https://example.invalid/b.png"])
        # A dangling embedded reference next to the link: no hash to compare, so both sides are listed.
        dangling = picture("rId9").replace('r:embed="rId9"', 'r:embed="rId9" r:link="rId6"')
        make_docx(self.old, anchored("Figure:", picture("rId6", "link")),
                  relationships=image_rel("rId6", "https://example.invalid/b.png", external=True))
        make_docx(self.new, anchored("Figure:", dangling),
                  relationships=image_rel("rId6", "https://example.invalid/b.png", external=True))
        self.assertEqual(self.section(self.review(), "Images"),
                         ["- removed image 1 (word/document.xml): linked to https://example.invalid/b.png",
                          "+ added image 1 (word/document.xml): with a missing media part, linked to https://example.invalid/b.png"])
        write(self.new, "second picture", "https://example.invalid/b.png")
        make_docx(self.old, paragraph("Figure:"))
        (line,) = self.section(self.review(), "Images")
        self.assertRegex(line, r"^\+ added image 1 \(word/document\.xml\): 14 bytes, sha256 [0-9a-f]{12}, "
                               r"linked to https://example\.invalid/b\.png$")

    def write_alt(self, path: Path, descr: str | None, *, title: str | None = None, data: str = "picture") -> None:
        make_docx(path, anchored("Figure:", described_picture("rId5", descr, title=title)),
                  extra={"word/media/image1.png": data}, relationships=image_rel("rId5", "media/image1.png"))

    def test_alt_text_changes(self) -> None:
        self.write_alt(self.old, "A red cat")
        self.write_alt(self.new, "A blue dog")
        report = self.review()
        # The picture's line shows its alt text (#132).
        self.assertEqual(self.section(report, "Prose")[-2:], [f"-Figure:[Image {short_hash('picture')}: A red cat]",
                                                              f"+Figure:[Image {short_hash('picture')}: A blue dog]"])
        self.assertEqual(self.section(report, "Images"),
                         ['~ image 1 (word/document.xml) alt text: "A red cat" → "A blue dog"'])
        self.write_alt(self.new, None)
        self.assertEqual(self.section(self.review(), "Images"),
                         ['~ image 1 (word/document.xml) alt text: "A red cat" → (none)'])
        self.write_alt(self.old, None)
        self.write_alt(self.new, "A red cat", title="Cat")
        self.assertEqual(self.section(self.review(), "Images"),
                         ['~ image 1 (word/document.xml) alt text: (none) → "A red cat"; alt title: (none) → "Cat"'])
        self.write_alt(self.old, "A red cat", data="first")
        self.write_alt(self.new, "A blue dog", data="second")
        self.assertEqual(self.section(self.review(), "Images"),
                         ['~ image 1 (word/document.xml) replaced; alt text: "A red cat" → "A blue dog"'])
        self.write_alt(self.new, "A red cat", data="first")
        self.assertNotIn("Images", self.review(code=0))
        # An added or removed image shows its alt text.
        make_docx(self.old, paragraph("Figure:"))
        self.write_alt(self.new, "A red cat", title="Cat")
        (line,) = self.section(self.review(), "Images")
        self.assertRegex(line, r'^\+ added image 1 \(word/document\.xml\): 7 bytes, sha256 [0-9a-f]{12}, '
                               r'alt text "A red cat", alt title "Cat"$')

    def test_alt_text_stays_on_one_line_and_is_escaped_in_markdown(self) -> None:
        self.write_alt(self.old, "A *red* cat\n+ added image 9")
        self.write_alt(self.new, "[A dog](https://example.invalid) <b>")
        line = '~ image 1 (word/document.xml) alt text: "A *red* cat + added image 9" → "[A dog](https://example.invalid) <b>"'
        self.assertEqual(self.section(self.review(), "Images"), [line])
        self.assertIn('- `~` image 1 (word/document.xml) alt text\\: "A \\*red\\* cat + added image 9" → '
                      '"\\[A dog\\](https\\://example.invalid) &lt;b&gt;"\n', self.markdown())

    def test_wordart_changes(self) -> None:
        title = "Charts, diagrams and embedded objects"

        def write(path: Path, *texts: str) -> None:
            make_docx(path, "".join(f"<w:p><w:r>{vml_wordart(t)}</w:r></w:p>" for t in texts))

        write(self.old, "SALE")
        write(self.new, "CLOSED")
        report = self.review()
        self.assertIn("Prose: no changes", report)
        self.assertEqual(self.section(report, title), ['~ WordArt 1 (word/document.xml): "SALE" → "CLOSED"'])
        self.assertIn(f'### {title}\n\n- `~` WordArt 1 (word/document.xml)\\: "SALE" → "CLOSED"\n', self.markdown())
        write(self.new, "SALE", "OPEN")
        self.assertEqual(self.section(self.review(), title), ['+ added WordArt 2 (word/document.xml): "OPEN"'])
        write(self.new)
        self.assertEqual(self.section(self.review(), title), ['- removed WordArt 1 (word/document.xml): "SALE"'])
        # Document text in the report stays on one line and renders literally in Markdown.
        write(self.new, "*SALE*\n+ added chart 1")
        self.assertEqual(self.section(self.review(), title),
                         ['~ WordArt 1 (word/document.xml): "SALE" → "*SALE* + added chart 1"'])
        self.assertIn('- `~` WordArt 1 (word/document.xml)\\: "SALE" → "\\*SALE\\* + added chart 1"\n', self.markdown())

    def test_equation_and_symbol_edits(self) -> None:
        def write(path: Path, power: str = "2", char: str = "F061", font: str = "Symbol") -> None:
            make_docx(path, f'<w:p>{run("Energy: ")}{equation(energy(power))}{symbol(char, font)}</w:p>')

        write(self.old)
        write(self.new, "3")
        report = self.review()
        # The prose shows what changed inside the equation; the fingerprint says which one changed.
        self.assertIn("\n-Energy: [Math: E=mc^2]α\n+Energy: [Math: E=mc^3]α\n", report)
        self.assertEqual(self.section(report, "Equations and symbols"), ["~ equation 1 (word/document.xml) changed"])
        marked = self.pilcrow("review", "--word-diff", "old.docx", "new.docx", code=1).stdout.decode("utf-8")
        self.assertIn("\n~ Energy: [Math: E=mc^[-2-]{+3+}]α\n", marked)
        self.assertIn("\nEquations and symbols:\n~ equation 1 (word/document.xml) changed\n", marked)
        # A Symbol-font character's edit shows in the prose too (#88); the fingerprint line is as before.
        write(self.new, char="F062")
        report = self.review()
        self.assertIn("\n-Energy: [Math: E=mc^2]α\n+Energy: [Math: E=mc^2]β\n", report)
        self.assertNotIn("Prose: no changes", report)
        self.assertEqual(self.section(report, "Equations and symbols"),
                         ["~ symbol 1 (word/document.xml): F061 (Symbol) → F062 (Symbol)"])
        write(self.new, font="Wingdings")
        report = self.review()
        self.assertIn("\n-Energy: [Math: E=mc^2]α\n+Energy: [Math: E=mc^2][Unsupported sym]\n", report)
        self.assertEqual(self.section(report, "Equations and symbols"),
                         ["~ symbol 1 (word/document.xml): F061 (Symbol) → F061 (Wingdings)"])
        write(self.new)
        self.assertNotIn("Equations and symbols", self.review(code=0))

    def test_equations_and_symbols_are_numbered_by_kind_and_added_or_removed(self) -> None:
        def write(path: Path, *maths: str) -> None:
            make_docx(path, f'<w:p>{symbol()}{"".join(equation(m) for m in maths)}{symbol("F062")}</w:p>')

        write(self.old, "a", "b")
        write(self.new, "a", "c")
        self.assertEqual(self.section(self.review(), "Equations and symbols"), ["~ equation 2 (word/document.xml) changed"])
        write(self.new, "z", "a", "b")
        (added,) = self.section(self.review(), "Equations and symbols")
        self.assertRegex(added, r"^\+ added equation 1 \(word/document\.xml\), sha256 [0-9a-f]{12}$")
        write(self.new, "b")
        (removed,) = self.section(self.review(), "Equations and symbols")
        self.assertRegex(removed, r"^- removed equation 1 \(word/document\.xml\), sha256 [0-9a-f]{12}$")
        # Companions from before objects were recorded have no key: read as no objects.
        make_docx(self.old, paragraph("Plain."))
        make_docx(self.new, paragraph("Plain.") + f"<w:p>{symbol()}</w:p>")
        lines = self.section(self.review(), "Equations and symbols")
        self.assertEqual(lines, ["+ added symbol 1 (word/document.xml): F061 (Symbol)"])

    def write_objects(self, path: Path, body: str = OBJECT_BODY, relationships: str = OBJECT_RELS,
                      **parts: str) -> None:
        make_docx(path, body, extra=object_parts(**parts), relationships=relationships)

    def test_chart_diagram_embedded_object_and_chunk_edits(self) -> None:
        self.write_objects(self.old)
        title = "Charts, diagrams and embedded objects"
        for edit, line in (({"value": "99"}, "~ chart 1 (word/document.xml) changed"),
                           ({"node": "Build"}, "~ diagram 1 (word/document.xml) changed"),
                           ({"workbook": "workbook v2"}, "~ embedded object 1 (Excel.Sheet.12, word/document.xml) changed"),
                           ({"chunk": "Other text"}, "~ imported chunk 1 (word/document.xml) changed")):
            with self.subTest(edit=edit):
                self.write_objects(self.new, **edit)
                report = self.review()
                if "node" in edit:  # a diagram's text is prose
                    self.assertIn("\n-- Plan\n+- Build\n", report)
                else:
                    self.assertIn("Prose: no changes", report)
                self.assertEqual(self.section(report, title), [line])
                self.assertNotIn("Equations and symbols", report)
                markdown = self.markdown()
                self.assertIn(f"### {title}\n\n- `~` {line[2:]}\n", markdown)
        self.write_objects(self.new)
        self.assertNotIn(title, self.review(code=0))

    def test_a_diagram_node_edit_shows_in_the_prose_diff(self) -> None:
        def write(path: Path, step: str) -> None:
            data = outline(("1", "0", "Plan"), ("2", "1", step), ("3", "0", "Review"))
            make_docx(path, f'<w:p>{run("Steps:")}<w:r>{smartart("dgm")}</w:r></w:p>',
                      extra={"word/diagrams/data1.xml": data}, relationships=rel("dgm", "diagramData", "diagrams/data1.xml"))

        write(self.old, "Gather the requirements")
        write(self.new, "Gather the needs")
        report = self.review()
        self.assertIn("\n [Diagram]\n \n - Plan\n-  - Gather the requirements\n+  - Gather the needs\n - Review\n", report)
        self.assertEqual(self.section(report, "Charts, diagrams and embedded objects"),
                         ["~ diagram 1 (word/document.xml) changed"])
        self.assertIn("\n-  - Gather the requirements\n+  - Gather the needs\n", self.markdown())
        marked = self.pilcrow("review", "--word-diff", "old.docx", "new.docx", code=1).stdout.decode("utf-8")
        self.assertIn("\n~   - Gather the [-requirements-]{+needs+}\n", marked)

    def test_a_chart_series_rename_shows_in_the_prose_diff(self) -> None:
        def write(path: Path, series: str) -> None:
            make_docx(path, anchored("Figure:", chart("chart")), extra=chart_parts(quarterly(series)),
                      relationships=rel("chart", "chart", "charts/chart1.xml"))

        write(self.old, "2026")
        write(self.new, "2026 forecast")
        report = self.review()
        self.assertIn("\n Series: 2025\n-Series: 2026\n+Series: 2026 forecast\n Category: Q1\n", report)
        self.assertEqual(self.section(report, "Charts, diagrams and embedded objects"),
                         ["~ chart 1 (word/document.xml) changed"])
        self.assertIn("\n-Series: 2026\n+Series: 2026 forecast\n", self.markdown())
        marked = self.pilcrow("review", "--word-diff", "old.docx", "new.docx", code=1).stdout.decode("utf-8")
        self.assertIn("\n~ Series: 2026{+ forecast+}\n", marked)

    def test_a_ruby_guide_edit_shows_in_the_prose_diff(self) -> None:
        make_docx(self.old, f"<w:p>{run('Read ')}{ruby('漢字', 'かんじ')}{run(' here.')}</w:p>")
        make_docx(self.new, f"<w:p>{run('Read ')}{ruby('漢字', 'かんし')}{run(' here.')}</w:p>")
        report = self.review()
        self.assertIn("\n-Read 漢字(かんじ) here.\n+Read 漢字(かんし) here.\n", report)

    def test_a_tracked_paragraph_join_shows_in_the_prose_diff(self) -> None:
        # Both documents also hold a tracked new paragraph, so before #90 their companions were
        # byte-identical and the join was a silent edit.
        tail = marked("A tracked new paragraph.", "ins")
        make_docx(self.old, paragraph("The first half ends here") + paragraph("and the second half follows.") + tail)
        make_docx(self.new, marked("The first half ends here") + paragraph("and the second half follows.") + tail)
        report = self.review()
        self.assertIn("\n-The first half ends here\n-\n-and the second half follows.\n"
                      "+The first half ends hereand the second half follows.\n", report)

    def test_a_save_that_renumbers_chart_axes_is_no_change(self) -> None:
        # LibreOffice gives every c:axId and c:crossAx a new random value on each save (#77).
        def write(path: Path, ids: tuple[str, str], value: str = "10") -> None:
            make_docx(path, anchored("Figure:", chart("chart")), extra=chart_parts(crossed_chart(ids, value=value)),
                      relationships=rel("chart", "chart", "charts/chart1.xml"))

        write(self.old, ("77217256", "2760290"))
        write(self.new, ("90904435", "24668023"))
        report = self.review(code=0)
        self.assertIn("Prose: no changes", report)
        self.assertNotIn("Charts, diagrams and embedded objects", report)
        write(self.new, ("90904435", "24668023"), value="99")
        self.assertEqual(self.section(self.review(), "Charts, diagrams and embedded objects"),
                         ["~ chart 1 (word/document.xml) changed"])

    def test_objects_are_numbered_by_kind_and_added_or_removed(self) -> None:
        self.write_objects(self.old)
        added = OBJECT_BODY.replace("</w:p>", f'<w:r>{chart("chart")}</w:r></w:p>', 1)
        self.write_objects(self.new, added)
        (line,) = self.section(self.review(), "Charts, diagrams and embedded objects")
        self.assertRegex(line, r"^\+ added chart 2 \(word/document\.xml\): sha256 [0-9a-f]{12}$")
        self.write_objects(self.new, OBJECT_BODY.replace(alt_chunk("chunk"), ""))
        (line,) = self.section(self.review(), "Charts, diagrams and embedded objects")
        self.assertRegex(line, r"^- removed imported chunk 1 \(word/document\.xml\): sha256 [0-9a-f]{12}$")
        # A part that goes missing, or a link that changes target, is removed and added.
        self.write_objects(self.new, relationships=OBJECT_RELS.replace("charts/chart1.xml", "charts/missing.xml"))
        lines = self.section(self.review(), "Charts, diagrams and embedded objects")
        self.assertEqual(len(lines), 2)
        self.assertRegex(lines[0], r"^- removed chart 1 \(word/document\.xml\): sha256 [0-9a-f]{12}$")
        self.assertEqual(lines[1], "+ added chart 1 (word/document.xml): with a missing part")
        for path, target in ((self.old, "file:///C:/a.xlsx"), (self.new, "file:///C:/b.xlsx")):
            make_docx(path, f'<w:p><w:r>{ole_object("link", kind="Link")}</w:r></w:p>',
                      relationships=rel("link", "oleObject", target, external=True))
        self.assertEqual(self.section(self.review(), "Charts, diagrams and embedded objects"), [
            "- removed embedded object 1 (Excel.Sheet.12, word/document.xml): linked to file:///C:/a.xlsx",
            "+ added embedded object 1 (Excel.Sheet.12, word/document.xml): linked to file:///C:/b.xlsx",
        ])

    def test_object_and_equation_sections_are_separate(self) -> None:
        def write(path: Path, math: str = "E=mc2", **parts: str) -> None:
            self.write_objects(path, f"<w:p>{equation(math)}</w:p>" + OBJECT_BODY, **parts)

        write(self.old)
        write(self.new, value="99")
        report = self.review()
        self.assertNotIn("Equations and symbols", report)
        self.assertEqual(self.section(report, "Charts, diagrams and embedded objects"),
                         ["~ chart 1 (word/document.xml) changed"])
        write(self.new, "E=mc3")
        report = self.review()
        self.assertNotIn("Charts, diagrams and embedded objects", report)
        self.assertEqual(self.section(report, "Equations and symbols"), ["~ equation 1 (word/document.xml) changed"])

    def test_an_equation_moved_across_a_chart_is_reported(self) -> None:
        # Each section's own entries stay the same; the prose shows the block-level equation moving.
        math = equation("x", para=True)
        self.write_objects(self.old, math + OBJECT_BODY)
        self.write_objects(self.new, OBJECT_BODY + math)
        report = self.review()
        self.assertIn("\n-[Math: x]\n", report)
        self.assertIn("\n+[Math: x]\n", report)
        self.assertNotIn("Equations and symbols", report)
        self.assertNotIn("Charts, diagrams and embedded objects", report)
        self.assertIn("\n\nObjects: equations or symbols moved relative to charts, diagrams or embedded objects\n",
                      report)

    def write_ole(self, prog_id_xml: str) -> None:
        """An old and new OLE object whose embeddings differ; ``prog_id_xml`` is the raw attribute value."""
        for path, workbook in ((self.old, "v1"), (self.new, "v2")):
            obj = ole_object("ole", "PROG").replace('ProgID="PROG"', f'ProgID="{prog_id_xml}"')
            make_docx(path, f"<w:p><w:r>{obj}</w:r></w:p>", extra={"word/embeddings/oleObject1.bin": workbook},
                      relationships=rel("ole", "oleObject", "embeddings/oleObject1.bin"))

    def test_markdown_escapes_an_embedded_object_prog_id(self) -> None:
        self.write_ole("Evil*&lt;b&gt;`x`[y](https://example.invalid)")
        self.assertEqual(self.section(self.review(), "Charts, diagrams and embedded objects"),
                         ["~ embedded object 1 (Evil*<b>`x`[y](https://example.invalid), word/document.xml) changed"])
        self.assertIn("- `~` embedded object 1 (Evil\\*&lt;b&gt;\\`x\\`\\[y\\](https\\://example.invalid), "
                      "word/document.xml) changed\n", self.markdown())

    def test_a_line_break_in_a_prog_id_stays_on_its_line(self) -> None:
        # An attribute can carry a line break as a character reference.
        self.write_ole("X&#10;+ added chart 7")
        self.assertEqual(self.section(self.review(), "Charts, diagrams and embedded objects"),
                         ["~ embedded object 1 (X + added chart 7, word/document.xml) changed"])

    def test_bullet_to_number_list_format_change(self) -> None:
        body = list_item("First.", "1") + list_item("Second.", "1")
        for path, lvl in ((self.old, level(0, "bullet", "•")), (self.new, level(0, "decimal", "%1."))):
            make_docx(path, body, extra={"word/numbering.xml": numbering(abstract_num("0", lvl), num("1", "0"))},
                      relationships=NUMBERING_REL)
        report = self.review()
        # Since #113 the marker kind is prose: both items read as changed lines.
        self.assertEqual(self.section(report, "Prose")[3:], ["-- First.", "+1. First.", " ", "-- Second.", "+1. Second."])
        self.assertEqual(self.section(report, "Lists"),
                         ['~ list 1 level 0: bullet → decimal; level text "•" → "%1."'])

    def steps_docx(self, path: Path, steps: list[str], supplies: list[str], supplies_numbered: bool = False) -> None:
        """The #113 reproduction: a numbered list of steps, a paragraph, then a list of supplies."""
        body = (paragraph("Steps:") + "".join(list_item(text, "1") for text in steps)
                + paragraph("Supplies:") + "".join(list_item(text, "2") for text in supplies))
        definitions = numbering(abstract_num("0", level(0, "decimal", "%1.")), abstract_num("1", level(0)),
                                abstract_num("2", level(0, "decimal", "%1.")),
                                num("1", "0"), num("2", "2" if supplies_numbered else "1"))
        make_docx(path, body, extra={"word/numbering.xml": definitions}, relationships=NUMBERING_REL)

    def test_a_numbered_list_reads_apart_from_a_bullet_list(self) -> None:
        self.steps_docx(self.old, ["Open the file.", "Sign it."], ["Pen.", "Paper."])
        self.steps_docx(self.new, ["Open the file.", "Sign it."], ["Pen.", "Paper."], supplies_numbered=True)
        from pilcrow.extract import extract

        self.assertEqual(extract(self.old).prose,
                         "Steps:\n\n1. Open the file.\n\n1. Sign it.\n\nSupplies:\n\n- Pen.\n\n- Paper.\n")
        report = self.review()
        self.assertNotIn("Prose: no changes", report)
        self.assertEqual(self.section(report, "Prose")[3:],
                         [" ", " Supplies:", " ", "-- Pen.", "+1. Pen.", " ", "-- Paper.", "+1. Paper."])
        marked = self.pilcrow("review", "--word-diff", "old.docx", "new.docx", code=1).stdout.decode("utf-8")
        self.assertEqual(self.section(marked, "Prose")[3:],
                         [" ", " Supplies:", " ", "~ [---]{+1.+} Pen.", " ", "~ [---]{+1.+} Paper."])

    def test_inserting_a_numbered_item_adds_one_line(self) -> None:
        self.steps_docx(self.old, ["Open the file.", "Sign it.", "Send it."], ["Pen."])
        self.steps_docx(self.new, ["Read the terms.", "Open the file.", "Sign it.", "Send it."], ["Pen."])
        diff = [line for line in self.section(self.review(), "Prose")[3:] if line[:1] in {"-", "+"}]
        # One added item line and its blank separator; no other line changes.
        self.assertEqual(diff, ["+", "+1. Read the terms."])

    def test_a_typed_number_in_a_numbered_item_lines_up(self) -> None:
        # The #107 reproduction inside a numbered list: typed clause numbers after the "1." marker.
        def clauses(path: Path, texts: list[str]) -> None:
            make_docx(path, "".join(list_item(f"{n}. {text}", "1") for n, text in enumerate(texts, start=12)),
                      extra={"word/numbering.xml": numbering(abstract_num("0", level(0, "decimal", "%1.")),
                                                             num("1", "0"))},
                      relationships=NUMBERING_REL)

        old = ["This agreement covers support.", "The term is one year.", "Notices go by post."]
        clauses(self.old, old)
        clauses(self.new, [old[0], "The Customer pays monthly.", *old[1:]])
        marked = self.pilcrow("review", "--word-diff", "old.docx", "new.docx", code=1).stdout.decode("utf-8")
        self.assertEqual(self.section(marked, "Prose")[3:], [
            " 1. 12. This agreement covers support.", "+", "+1. 13. The Customer pays monthly.", " ",
            "~ 1. [-13-]{+14+}. The term is one year.", " ", "~ 1. [-14-]{+15+}. Notices go by post."])

    def test_a_warning_only_in_new_is_listed(self) -> None:
        make_docx(self.old, paragraph("Figure:"))
        make_docx(self.new, anchored("Figure:", picture("rId5")), extra={"word/media/image1.png": "picture"},
                  relationships=image_rel("rId5", "media/image1.png"))
        report = self.review()
        warnings = self.section(report, "Warnings")
        self.assertTrue(warnings, report)
        self.assertTrue(all(line.startswith("+ added: ") for line in warnings), warnings)
        self.assertIn("+ added: Images are compared by content hash only; size, position, cropping, and alt text are not compared.",
                      warnings)
        footer = self.section(report, "Coverage warnings (either side)")
        self.assertEqual(len(footer), len(set(footer)))

    def test_refreshed_dates_and_page_numbers_are_not_prose_changes(self) -> None:
        # The #96 reproduction: re-opened the next day, with one page added.
        volatile_docx(self.old)
        volatile_docx(self.new, "2 December 2026", "4", "13")
        self.assertEqual(self.review(code=0), f"Review: old.docx → new.docx\n\nProse: no changes\n\n{CAVEAT}\n")

    def test_a_volatile_fields_changed_code_is_named_and_makes_check_stale(self) -> None:
        volatile_docx(self.old)
        volatile_docx(self.new, "2026-12-02", date_format="yyyy-MM-dd")
        report = self.review()
        self.assertIn("Prose: no changes", report)
        self.assertEqual(self.section(report, "Fields"), ["~ field 1 (DATE) in word/document.xml: instruction changed"])
        source = self.root / "essay.docx"
        shutil.copy(self.old, source)
        self.pilcrow("export", source)
        shutil.copy(self.new, source)
        self.pilcrow("check", source, code=1)

    def test_a_changed_non_volatile_result_is_still_a_prose_change(self) -> None:
        def body(ref: str, note: str, citation: str) -> str:
            return ("<w:p>" + run("See ") + complex_field(code(r" REF _Ref1 \h "), run(ref)) + run(". Note ")
                    + complex_field(code(r" NOTEREF _Ref2 \h "), run(note)) + run(" shows it ")
                    + '<w:fldSimple w:instr=" ADDIN ZOTERO_ITEM CSL_CITATION {} "><w:r><w:t>'
                    + citation + "</w:t></w:r></w:fldSimple>" + run(".") + "</w:p>")

        make_docx(self.old, body("section 2", "3", "(Smith, 2024)"))
        make_docx(self.new, body("section 4", "5", "(Jones, 2025)"))
        report = self.review()
        self.assertIn("-See section 2.", report)
        self.assertIn("+See section 4.", report)
        self.assertIn("+Note 5 shows it (Jones, 2025).", report)
        self.assertNotIn("Fields:", report)

    def test_inserting_an_early_caption_adds_one_caption_line(self) -> None:
        # The #100 reproduction: one figure inserted before three captioned ones.
        caption_docx(self.old, ["Setup", "Method", "Results"])
        caption_docx(self.new, ["Overview", "Setup", "Method", "Results"], ref="4")
        report = self.review()
        prose = report.split("\n\nFields:")[0]
        diff = [line for line in prose.split("\n") if line[:1] in {"-", "+"} and not line.startswith(("---", "+++"))]
        # The cross-reference keeps its saved text, so its refreshed result is still one changed line.
        self.assertEqual(diff, ["+Figure [SEQ]: Overview.", "+", "-As Figure 3 shows, the rate rises.",
                                "+As Figure 4 shows, the rate rises."])
        self.assertEqual(self.section(report, "Fields"), ["+ added field 4 (SEQ) in word/document.xml"])

    def test_inserting_a_typed_number_clause_renumbers_the_later_ones(self) -> None:
        # The #107 reproduction: a clause inserted before clauses with typed numbers, the later ones renumbered.
        def clauses(path: Path, texts: list[str]) -> None:
            make_docx(path, "".join(paragraph(f"{n}. {text}") for n, text in enumerate(texts, start=1)))

        old = ["This agreement covers support.", "The term is one year.", "Notices go by post.", "English law applies."]
        clauses(self.old, old)
        clauses(self.new, [old[0], "The Customer pays monthly.", *old[1:]])
        result = self.pilcrow("review", "--word-diff", "old.docx", "new.docx", code=1)
        self.assertEqual(self.section(result.stdout.decode("utf-8"), "Prose"), [
            "--- OLD", "+++ NEW", "@@ -1,7 +1,9 @@", " 1. This agreement covers support.", "+",
            "+2. The Customer pays monthly.", " ", "~ [-2-]{+3+}. The term is one year.", " ",
            "~ [-3-]{+4+}. Notices go by post.", " ", "~ [-4-]{+5+}. English law applies."])
        # Clauses of several sentences: the number stays on the clause's first line.
        old = ["Scope. This covers support.", "Term. It lasts one year.", "Notices. Write to us."]
        clauses(self.old, old)
        clauses(self.new, [old[0], "Payment. The Customer pays monthly.", *old[1:]])
        result = self.pilcrow("review", "--word-diff", "old.docx", "new.docx", code=1)
        self.assertEqual(self.section(result.stdout.decode("utf-8"), "Prose")[3:], [
            " 1. Scope.", " This covers support.", "+", "+2. Payment.", "+The Customer pays monthly.", " ",
            "~ [-2-]{+3+}. Term.", " It lasts one year.", " ", "~ [-3-]{+4+}. Notices.", " Write to us."])

    def test_an_inserted_autonum_clause_reads_as_one_line(self) -> None:
        def clauses(path: Path, texts: list[str]) -> None:
            make_docx(path, "".join("<w:p>" + complex_field(code(" AUTONUM "), run(f"{n}.")) + run(f" {text}") + "</w:p>"
                                    for n, text in enumerate(texts, start=1)))

        old = ["The term is one year.", "Notices go by post."]
        clauses(self.old, old)
        clauses(self.new, ["The Customer pays monthly.", *old])
        self.assertEqual(self.section(self.review(), "Fields"), ["+ added field 3 (AUTONUM) in word/document.xml"])
        # Since #109 the number reads [AUTONUM], so the later clauses are unchanged lines.
        result = self.pilcrow("review", "--word-diff", "old.docx", "new.docx", code=1)
        self.assertEqual(self.section(result.stdout.decode("utf-8"), "Prose")[3:], [
            "+[AUTONUM] The Customer pays monthly.", "+", " [AUTONUM] The term is one year.", " ",
            " [AUTONUM] Notices go by post."])

    def test_inserting_an_automatic_number_clause_adds_one_clause_line(self) -> None:
        # The #109 reproduction: one clause inserted in front of four numbered by LISTNUM or AUTONUM fields.
        old = ["The tenant pays rent monthly.", "The landlord repairs the roof.", "Notices go by post.",
               "English law applies."]
        cases = [(LISTNUM_CLAUSE, ")", "[LISTNUM]", "", "LISTNUM"), (" AUTONUM ", ".", "[AUTONUM]", "", "AUTONUM"),
                 (" AUTONUMLGL ", ".", "[AUTONUMLGL]", "", "AUTONUMLGL"),
                 (" LISTNUM LegalDefault ", ".", "[LISTNUM]", "Clause ", "LISTNUM")]
        for instruction, suffix, token, label, command in cases:
            with self.subTest(instruction=instruction, label=label):
                clause_docx(self.old, old, instruction=instruction, suffix=suffix, label=label)
                clause_docx(self.new, ["Definitions apply throughout.", *old], instruction=instruction, suffix=suffix,
                            label=label)
                report = self.review()
                prose = report.split("\n\nFields:")[0]
                diff = [line for line in prose.split("\n") if line[:1] in {"-", "+"} and not line.startswith(("---", "+++"))]
                self.assertEqual(diff, [f"+{label}{token} Definitions apply throughout.", "+"])
                self.assertEqual(self.section(report, "Fields"), [f"+ added field 5 ({command}) in word/document.xml"])
                marked = self.pilcrow("review", "--word-diff", "old.docx", "new.docx", code=1).stdout.decode("utf-8")
                self.assertEqual(self.section(marked, "Prose")[3:], [
                    f"+{label}{token} Definitions apply throughout.", "+", f" {label}{token} {old[0]}", " ",
                    f" {label}{token} {old[1]}"])

    def test_renumbered_automatic_numbers_are_not_prose_changes_and_check_stays_fresh(self) -> None:
        clauses = ["The tenant pays rent monthly.", "Notices go by post."]
        clause_docx(self.old, clauses)
        clause_docx(self.new, clauses, first=4)
        self.assertEqual(self.review(code=0), f"Review: old.docx → new.docx\n\nProse: no changes\n\n{CAVEAT}\n")
        source = self.root / "lease.docx"
        shutil.copy(self.old, source)
        self.pilcrow("export", source)
        shutil.copy(self.new, source)
        self.pilcrow("check", source)

    def test_a_listnum_start_at_switch_keeps_its_number_and_makes_check_stale(self) -> None:
        clauses = ["The tenant pays rent monthly."]
        clause_docx(self.old, clauses)
        clause_docx(self.new, clauses, instruction=r" LISTNUM NumberDefault \l 1 \s 5 ", first=5)
        report = self.review()
        self.assertIn("-[LISTNUM] The tenant pays rent monthly.\n+5) The tenant pays rent monthly.", report)
        self.assertEqual(self.section(report, "Fields"),
                         ["~ field 1 (LISTNUM) in word/document.xml: instruction changed"])
        source = self.root / "lease.docx"
        shutil.copy(self.old, source)
        self.pilcrow("export", source)
        shutil.copy(self.new, source)
        self.pilcrow("check", source, code=1)

    def test_renumbered_captions_are_not_prose_changes_and_check_stays_fresh(self) -> None:
        caption_docx(self.old, ["Setup", "Method", "Results"])
        caption_docx(self.new, ["Setup", "Method", "Results"], numbers=["4", "5", "6"])
        self.assertEqual(self.review(code=0), f"Review: old.docx → new.docx\n\nProse: no changes\n\n{CAVEAT}\n")
        source = self.root / "thesis.docx"
        shutil.copy(self.old, source)
        self.pilcrow("export", source)
        shutil.copy(self.new, source)
        self.pilcrow("check", source)

    def test_a_seq_fields_changed_code_is_named_and_makes_check_stale(self) -> None:
        caption_docx(self.old, ["Setup"])
        caption_docx(self.new, ["Setup"], identifier="Table")
        report = self.review()
        self.assertIn("Prose: no changes", report)
        self.assertEqual(self.section(report, "Fields"), ["~ field 1 (SEQ) in word/document.xml: instruction changed"])
        source = self.root / "thesis.docx"
        shutil.copy(self.old, source)
        self.pilcrow("export", source)
        shutil.copy(self.new, source)
        self.pilcrow("check", source, code=1)

    def test_inserting_a_chapter_adds_only_its_heading_and_caption(self) -> None:
        # The #103 reproduction: one chapter inserted before three with chapter-numbered captions.
        chapters = [("Intro", ["Setup"]), ("Method", ["Design", "Flow"]), ("Results", ["Rate"])]
        chapter_docx(self.old, chapters)
        chapter_docx(self.new, [("Background", ["Context"]), *chapters])
        report = self.review()
        prose = report.split("\n\nFields:")[0]
        diff = [line for line in prose.split("\n") if line[:1] in {"-", "+"} and not line.startswith(("---", "+++"))]
        self.assertEqual(diff, ["+# Background", "+", "+Figure [STYLEREF]-[SEQ]: Context.", "+"])
        self.assertEqual(self.section(report, "Fields"), ["+ added field 9 (STYLEREF) in word/document.xml",
                                                          "+ added field 10 (SEQ) in word/document.xml"])

    def test_renumbered_chapters_are_not_prose_changes_and_check_stays_fresh(self) -> None:
        chapters = [("Intro", ["Setup"]), ("Method", ["Design", "Flow"])]
        chapter_docx(self.old, chapters)
        chapter_docx(self.new, chapters, first=3)
        self.assertEqual(self.review(code=0), f"Review: old.docx → new.docx\n\nProse: no changes\n\n{CAVEAT}\n")
        source = self.root / "thesis.docx"
        shutil.copy(self.old, source)
        self.pilcrow("export", source)
        shutil.copy(self.new, source)
        self.pilcrow("check", source)

    def test_a_styleref_fields_changed_switch_is_named_and_makes_check_stale(self) -> None:
        chapter_docx(self.old, [("Intro", ["Setup"])])
        chapter_docx(self.new, [("Intro", ["Setup"])], instruction=r" STYLEREF 1 \n ")
        report = self.review()
        self.assertIn("Prose: no changes", report)
        self.assertEqual(self.section(report, "Fields"),
                         ["~ field 1 (STYLEREF) in word/document.xml: instruction changed"])
        source = self.root / "thesis.docx"
        shutil.copy(self.old, source)
        self.pilcrow("export", source)
        shutil.copy(self.new, source)
        self.pilcrow("check", source, code=1)

    def test_long_repetitive_metadata_is_aligned_quickly(self) -> None:
        # 4,000 identical field records: unchanged ones must not be aligned pairwise.
        field = '<w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>'
        make_docx(self.old, field * 4000 + paragraph("Old ending."))
        make_docx(self.new, field * 4000 + paragraph("New ending."))
        started = time.monotonic()
        report = self.review()
        self.assertLess(time.monotonic() - started, 15)
        self.assertNotIn("Fields:", report)
        make_docx(self.new, field * 3999 + paragraph("Old ending."))
        self.assertEqual(self.section(self.review(), "Fields"), ["- removed field 4000 (PAGE) in word/document.xml"])

    # Markdown

    def markdown(self, old: str = "old.docx", new: str = "new.docx", code: int = 1) -> str:
        result = self.pilcrow("review", "--format", "markdown", old, new, code=code)
        self.assertEqual(result.stderr, b"")
        return result.stdout.decode("utf-8")

    def test_text_is_the_default_format_and_unchanged(self) -> None:
        make_docx(self.old, paragraph("Opening sentence. The cat sat on the mat."))
        make_docx(self.new, paragraph("Opening sentence. The dog sat on the mat."))
        changed = ("Review: old.docx → new.docx\n\nProse:\n--- OLD\n+++ NEW\n@@ -1,2 +1,2 @@\n"
                   " Opening sentence.\n-The cat sat on the mat.\n+The dog sat on the mat.\n\n"
                   "Coverage warnings (either side):\n"
                   "  Formatting and page layout are not compared; unchanged prose is not an identical document.\n\n"
                   "Only the prose and review metadata Pilcrow extracts are compared"
                   " (not a complete document comparison).\n")
        unchanged = f"Review: old.docx → old.docx\n\nProse: no changes\n\n{CAVEAT}\n"
        for new, code, expected in (("new.docx", 1, changed), ("old.docx", 0, unchanged)):
            default = self.pilcrow("review", "old.docx", new, code=code).stdout
            self.assertEqual(default, expected.encode("utf-8"))
            self.assertEqual(self.pilcrow("review", "--format", "text", "old.docx", new, code=code).stdout, default)
            self.assertEqual(self.pilcrow("review", "old.docx", new, "--format=text", code=code).stdout, default)

    def test_markdown_report_shape(self) -> None:
        make_docx(self.old, paragraph("Opening sentence. The cat sat on the mat."))
        make_docx(self.new, paragraph("Opening sentence. The dog sat on the mat."))
        self.assertEqual(self.markdown(), (
            "## Review: `old.docx` → `new.docx`\n\n### Prose\n\n```diff\n--- OLD\n+++ NEW\n@@ -1,2 +1,2 @@\n"
            " Opening sentence.\n-The cat sat on the mat.\n+The dog sat on the mat.\n```\n\n"
            "### Coverage warnings (either side)\n\n"
            "- Formatting and page layout are not compared; unchanged prose is not an identical document.\n\n"
            "Only the prose and review metadata Pilcrow extracts are compared (not a complete document comparison).\n"))
        self.assertEqual(self.markdown("old.docx", "old.docx", code=0),
                         f"## Review: `old.docx` → `old.docx`\n\nProse: no changes\n\n{CAVEAT}\n")

    def test_the_diff_fence_is_longer_than_any_backtick_run_in_the_prose(self) -> None:
        make_docx(self.old, paragraph("Code: ``` here.") + paragraph("Before."))
        make_docx(self.new, paragraph("Code: ```` here.") + paragraph("```") + paragraph("````"))
        text = self.review()  # also checks the fenced block holds exactly the text diff
        report = self.markdown()
        lines = report.split("\n")
        opening = lines.index("`````diff")
        closing = lines.index("`````", opening)
        self.assertEqual(lines[opening + 1:closing], self.section(text, "Prose"))
        self.assertIn("+````", lines[opening + 1:closing])
        # Nothing inside could close a fence of five backticks.
        self.assertFalse(any(set(line.strip()) == {"`"} and len(line.strip()) >= 5 for line in lines[opening + 1:closing]))

    def test_hostile_document_text_is_escaped_outside_the_diff(self) -> None:
        hostile = "# heading *emphasis* [link](x) ![img](x) <script> &amp; | `tick"
        link = f'<w:p><w:hyperlink r:id="link">{run(hostile)}</w:hyperlink></w:p>'
        make_docx(self.old, paragraph("Body."))
        make_docx(self.new, f"<w:p>{start('1')}{run('Body.')}{end('1')}</w:p>{link}"
                  '<w:p><w:ins w:id="7" w:author="Mallory &lt;b&gt;|*x*"><w:r><w:t>Inserted.</w:t></w:r></w:ins></w:p>',
                  extra={"word/comments.xml": comments_part({"1": hostile})},
                  relationships=COMMENTS_REL + f'<Relationship Id="link" Type="{R}/hyperlink" '
                                               'Target="https://example.invalid/a_b*c" TargetMode="External"/>')
        self.review()
        report = self.markdown()
        fence = report.index("```diff\n")
        outside = report[:fence] + report[report.index("\n```\n", fence) + 5:]
        escaped = r'"\# heading \*emphasis\* \[link\](x) \!\[img\](x) &lt;script&gt; &amp;amp; \| \`tick"'
        for title, marker in (("Comments", "comment by Ada"), ("Hyperlinks", "link")):
            section = outside.split(f"### {title}\n\n", 1)[1].split("\n\n", 1)[0]
            self.assertTrue(section.startswith(f"- `+` added {marker}"), section)
            self.assertIn(escaped, section)
        self.assertIn(r"→ https\://example.invalid/a\_b\*c", outside)
        self.assertIn(r"by Mallory &lt;b&gt;\|\*x\*\: ", outside)
        # Nothing from the document survives unescaped outside the fence.
        for raw in ("<script>", "[link](x)", "*emphasis*", "| `", "&amp; ", "<b>"):
            self.assertNotIn(raw, outside)
        self.assertEqual([line for line in outside.split("\n") if line.startswith("#")],
                         ["## Review: `old.docx` → `new.docx`", "### Prose", "### Comments", "### Tracked changes",
                          "### Hyperlinks", "### Warnings", "### Coverage warnings (either side)"])
        # The prose diff itself is verbatim.
        self.assertIn(f"+{hostile}\n", report[fence:])

    def test_www_after_an_underscore_is_not_autolinked(self) -> None:
        # GFM links "www." after "_", so its dot is escaped there too, not only after a word boundary.
        note = "see build_www.example.invalid and _WWW.other.invalid"
        make_docx(self.old, paragraph("Body."))
        make_docx(self.new, f"<w:p>{start('1')}{run('Body.')}{end('1')}</w:p>",
                  extra={"word/comments.xml": comments_part({"1": note})}, relationships=COMMENTS_REL)
        self.review()
        section = self.markdown().split("### Comments\n\n", 1)[1].split("\n\n", 1)[0]
        self.assertEqual(section, '- `+` added comment by Ada on "Body."\\: '
                                  '"see build\\_www\\.example.invalid and \\_WWW\\.other.invalid"')

    def test_markdown_header_labels_are_code_spans(self) -> None:
        make_docx(self.old, paragraph("Same."))
        shutil.copy(self.old, self.root / "a `b` #.docx")
        report = self.markdown("a `b` #.docx", "old.docx", code=0)
        self.assertTrue(report.startswith("## Review: ``a `b` #.docx`` → `old.docx`\n\n"), report)

    # Word marks (--word-diff)

    def test_word_diff_marks_the_changed_words_of_a_sentence(self) -> None:
        make_docx(self.old, paragraph("The supplier shall deliver the goods within 30 days. Payment is due on receipt."))
        make_docx(self.new, paragraph("The supplier may deliver the goods within 60 days. Payment is due on receipt."))
        tail = ("Coverage warnings (either side):\n"
                "  Formatting and page layout are not compared; unchanged prose is not an identical document.\n\n"
                "Only the prose and review metadata Pilcrow extracts are compared (not a complete document comparison).\n")
        result = self.pilcrow("review", "--word-diff", "old.docx", "new.docx", code=1)
        self.assertEqual(result.stderr, b"")
        self.assertEqual(result.stdout.decode("utf-8"), (
            "Review: old.docx → new.docx\n\nProse:\n--- OLD\n+++ NEW\n@@ -1,2 +1,2 @@\n"
            "~ The supplier [-shall-]{+may+} deliver the goods within [-30-]{+60+} days.\n"
            " Payment is due on receipt.\n\n" + tail))
        # Without the flag, the same documents give the whole-line diff, as before.
        plain = self.pilcrow("review", "old.docx", "new.docx", code=1).stdout.decode("utf-8")
        self.assertEqual(plain, (
            "Review: old.docx → new.docx\n\nProse:\n--- OLD\n+++ NEW\n@@ -1,2 +1,2 @@\n"
            "-The supplier shall deliver the goods within 30 days.\n"
            "+The supplier may deliver the goods within 60 days.\n"
            " Payment is due on receipt.\n\n" + tail))
        markdown = self.pilcrow("review", "--format", "markdown", "--word-diff", "old.docx", "new.docx", code=1)
        self.assertEqual(markdown.stderr, b"")
        self.assertEqual(markdown.stdout.decode("utf-8"), (
            "## Review: `old.docx` → `new.docx`\n\n### Prose\n\n```diff\n--- OLD\n+++ NEW\n@@ -1,2 +1,2 @@\n"
            "~ The supplier [-shall-]{+may+} deliver the goods within [-30-]{+60+} days.\n"
            " Payment is due on receipt.\n```\n\n"
            "### Coverage warnings (either side)\n\n"
            "- Formatting and page layout are not compared; unchanged prose is not an identical document.\n\n"
            "Only the prose and review metadata Pilcrow extracts are compared (not a complete document comparison).\n"))
        assert_same_report(self, result.stdout.decode("utf-8"), markdown.stdout.decode("utf-8"))
        # The flag changes no exit code: 0 for no changes, 2 for an input error.
        for args in (("--word-diff", "old.docx", "old.docx"), ("--format", "markdown", "--word-diff", "old.docx", "old.docx")):
            unchanged = self.pilcrow("review", *args, code=0).stdout
            self.assertEqual(unchanged, self.pilcrow("review", *(a for a in args if a != "--word-diff"), code=0).stdout)
        result = self.pilcrow("review", "--word-diff", "old.docx", "absent.docx", code=2)
        self.assertEqual(result.stdout, b"")

    def test_word_diff_falls_back_to_whole_lines(self) -> None:
        long = " ".join(f"word{n}" for n in range(200))
        cases = {
            "unequal line counts": ("Opening. The cat sat on the mat.", "Opening. The cat sat. It liked the mat."),
            "a dissimilar pair": ("Opening. The cat sat on the mat.", "Opening. Rain fell hard all night."),
            "one dissimilar pair in the block": ("Opening. The cat sat. The mat was red.",
                                                 "Opening. The dog sat. Rain fell hard all night."),
            "a line over the token cap": (f"Opening. {long} old.", f"Opening. {long} new."),
            "a mark sequence": ("Opening. Write [-x-] here.", "Opening. Write [-y-] here."),
        }
        for name, (old, new) in cases.items():
            with self.subTest(name):
                make_docx(self.old, paragraph(old))
                make_docx(self.new, paragraph(new))
                for form in ("text", "markdown"):
                    plain = self.pilcrow("review", "--format", form, "old.docx", "new.docx", code=1).stdout
                    marked = self.pilcrow("review", "--format", form, "--word-diff", "old.docx", "new.docx", code=1).stdout
                    self.assertEqual(marked, plain)
                    self.assertNotIn(b"\n~ ", marked)

    def test_word_diff_still_caps_a_very_large_change(self) -> None:
        make_docx(self.old, "".join(paragraph(f"Old sentence {n}.") for n in range(1500)))
        make_docx(self.new, "".join(paragraph(f"New sentence {n}.") for n in range(1500)))
        result = self.pilcrow("review", "--word-diff", "old.docx", "new.docx", code=1)
        prose = self.section(result.stdout.decode("utf-8"), "Prose")
        # Every sentence pairs, and the blank lines between paragraphs are unchanged
        # pairs shown as context: 3002 diff lines in all, 2000 shown.
        self.assertEqual(len(prose), 2001)
        self.assertEqual(prose[3:6], ["~ [-Old-]{+New+} sentence 0.", " ", "~ [-Old-]{+New+} sentence 1."])
        self.assertEqual(prose[-1], "… 1002 more diff lines omitted")

    def test_scattered_edits_in_a_long_document_are_one_line_each(self) -> None:
        """Issue #115: blank and repeated lines no longer pair up the wrong copies of a long document."""
        def body(edited: set[int]) -> str:
            paragraphs = []
            for k in range(40):
                text = f"Clause {k} binds the parties."
                edit = text.replace("binds", "bound") if k in edited else text
                paragraphs += [f"Chapter {k}", edit, "Yes.", text, "Yes.", text]
            return "".join(paragraph(text) for text in paragraphs)

        edited = {3, 11, 19, 27, 35}
        make_docx(self.old, body(set()))
        make_docx(self.new, body(edited))
        report = self.review()
        removed = [line for line in report.splitlines() if line.startswith("-") and line != "--- OLD"]
        added = [line for line in report.splitlines() if line.startswith("+") and line != "+++ NEW"]
        self.assertEqual(removed, [f"-Clause {k} binds the parties." for k in sorted(edited)])
        self.assertEqual(added, [f"+Clause {k} bound the parties." for k in sorted(edited)])
        marked = self.pilcrow("review", "--word-diff", "old.docx", "new.docx", code=1).stdout.decode("utf-8")
        self.assertEqual([line for line in marked.splitlines()
                          if line.startswith(("-", "+", "~")) and not line.startswith(("---", "+++"))],
                         [f"~ Clause {k} [-binds-]{{+bound+}} the parties." for k in sorted(edited)])

    # Invisible changes (issue #137)

    def invisible_reports(self) -> dict[tuple[str, bool], str]:
        """The text and Markdown reports of old.docx -> new.docx, with and without --word-diff."""
        reports = {}
        for form in ("text", "markdown"):
            for marks in (False, True):
                result = self.pilcrow("review", "--format", form, *(["--word-diff"] if marks else []),
                                      "old.docx", "new.docx", code=1)
                self.assertEqual(result.stderr, b"")
                reports[form, marks] = result.stdout.decode("utf-8")
        for marks in (False, True):
            assert_same_report(self, reports["text", marks], reports["markdown", marks])
        return reports

    def test_invisible_only_changes_are_explained(self) -> None:
        old = "The café opened in 2020. It serves coffee."
        first, second = " The café opened in 2020.", " It serves coffee."
        tail = ("Coverage warnings (either side):\n"
                "  Formatting and page layout are not compared; unchanged prose is not an identical document.\n\n"
                "Only the prose and review metadata Pilcrow extracts are compared (not a complete document comparison).\n")
        md_tail = ("### Coverage warnings (either side)\n\n"
                   "- Formatting and page layout are not compared; unchanged prose is not an identical document.\n\n"
                   "Only the prose and review metadata Pilcrow extracts are compared (not a complete document comparison).\n")
        # new paragraph, plain diff lines, --word-diff lines, the Invisible changes entry and its Markdown bullet.
        cases = {
            "NFC to NFD": (old.replace("é", "e\u0301"),
                           ["-The café opened in 2020.", "+The cafe\u0301 opened in 2020.", second],
                           ["~ The [-café-]{+cafe\u0301+} opened in 2020.", second],
                           "~ line 1: Unicode normalization changed (the text is the same once composed)",
                           "- `~` line 1\\: Unicode normalization changed (the text is the same once composed)"),
            "zero-width space": (old.replace("coffee", "cof\u200bfee"),
                                 [first, "-It serves coffee.", "+It serves cof\u200bfee."],
                                 [first, "~ It serves [-coffee-]{+cof⟨U+200B⟩fee+}."],
                                 "~ line 2: zero-width space (U+200B) added",
                                 "- `~` line 2\\: zero-width space (U+200B) added"),
            "soft hyphen": (old.replace("coffee", "cof\u00adfee"),
                            [first, "-It serves coffee.", "+It serves cof\u00adfee."],
                            [first, "~ It serves [-coffee-]{+cof⟨U+00AD⟩fee+}."],
                            "~ line 2: soft hyphen (U+00AD) added",
                            "- `~` line 2\\: soft hyphen (U+00AD) added"),
            "byte order mark": ("\ufeff" + old,
                                ["-The café opened in 2020.", "+\ufeffThe café opened in 2020.", second],
                                ["~ {+⟨U+FEFF⟩+}The café opened in 2020.", second],
                                "~ line 1: byte order mark (U+FEFF) added",
                                "- `~` line 1\\: byte order mark (U+FEFF) added"),
        }
        make_docx(self.old, paragraph(old))
        for name, (new, plain, marked, entry, bullet) in cases.items():
            with self.subTest(name):
                make_docx(self.new, paragraph(new))
                reports = self.invisible_reports()
                for marks, diff in ((False, plain), (True, marked)):
                    head = "--- OLD\n+++ NEW\n@@ -1,2 +1,2 @@\n" + "\n".join(diff)
                    self.assertEqual(reports["text", marks], (
                        f"Review: old.docx → new.docx\n\nProse:\n{head}\n\nInvisible changes:\n{entry}\n\n" + tail))
                    self.assertEqual(reports["markdown", marks], (
                        f"## Review: `old.docx` → `new.docx`\n\n### Prose\n\n```diff\n{head}\n```\n\n"
                        f"### Invisible changes\n\n{bullet}\n\n" + md_tail))
                # Removing the character again is worded as removed.
                make_docx(self.new, paragraph(old))
                make_docx(self.old, paragraph(new))
                self.assertIn("\n\nInvisible changes:\n" + entry.replace(" added", " removed") + "\n\n",
                              self.invisible_reports()["text", False])
                make_docx(self.old, paragraph(old))

    def test_joiners_and_visible_edits_are_ordinary_changes(self) -> None:
        cases = {
            # Persian: the zero-width non-joiner changes how the word renders.
            "ZWNJ": ("من می\u200cخواهم بروم.", "من میخواهم بروم.",
                     "~ من [-می\u200cخواهم-]{+میخواهم+} بروم."),
            # An emoji ZWJ sequence: one glyph becomes two.
            "ZWJ": ("Team 👩\u200d💻 here.", "Team 👩💻 here.", "~ Team 👩[-\u200d-]💻 here."),
            # An invisible change and a visible word edit on one line.
            "visible edit": ("It serves coffee.", "It serves cof\u200bfee daily.",
                             "~ It serves [-coffee-]{+cof⟨U+200B⟩fee daily+}."),
        }
        for name, (old, new, marked) in cases.items():
            with self.subTest(name):
                make_docx(self.old, paragraph(old))
                make_docx(self.new, paragraph(new))
                reports = self.invisible_reports()
                for report in reports.values():
                    self.assertNotIn("Invisible changes", report)
                self.assertEqual(self.section(reports["text", False], "Prose"),
                                 ["--- OLD", "+++ NEW", "@@ -1 +1 @@", f"-{old}", f"+{new}"])
                self.assertEqual(self.section(reports["text", True], "Prose"),
                                 ["--- OLD", "+++ NEW", "@@ -1 +1 @@", marked])

    def test_several_invisible_changes_are_listed_in_document_order(self) -> None:
        old = ["Alpha one.", "Kept.", "Bravo two.", "Charlie three."]
        new = ["Alpha one.", "Kept.", "Bravo\u200b two\u00ad.", "Charlie th\u200bree."]
        make_docx(self.old, "".join(paragraph(line) for line in old))
        make_docx(self.new, paragraph("Added first.") + "".join(paragraph(line) for line in new))
        reports = self.invisible_reports()
        # Paragraphs are separated by blank lines, so the new prose has them on lines 7 and 9.
        # Several kinds on one line join into one entry, in table (code point) order.
        expected = ["~ line 7: soft hyphen (U+00AD) added, zero-width space (U+200B) added",
                    "~ line 9: zero-width space (U+200B) added"]
        for marks in (False, True):
            self.assertEqual(self.section(reports["text", marks], "Invisible changes"), expected)

    # Invisible changes beside inserted or deleted paragraphs and inside moved prose (issue #151)

    def test_an_invisible_edit_beside_an_added_or_removed_paragraph_is_explained(self) -> None:
        old = ["Intro line.", "Alpha sentence here.", "Omega end."]
        new = ["Intro line.", "Alpha sentence\u00ad here.", "A brand new paragraph.", "Omega end."]
        for name, (before, after, verb, prose) in {
            "inserted": (old, new, "added", ["@@ -1,5 +1,7 @@", " Intro line.", " ", "-Alpha sentence here.",
                                              "+Alpha sentence\u00ad here.", "+", "+A brand new paragraph.",
                                              " ", " Omega end."]),
            "deleted": (new, old, "removed", ["@@ -1,7 +1,5 @@", " Intro line.", " ",
                                              "-Alpha sentence\u00ad here.", "-", "-A brand new paragraph.",
                                              "+Alpha sentence here.", " ", " Omega end."]),
        }.items():
            with self.subTest(name):
                make_docx(self.old, "".join(map(paragraph, before)))
                make_docx(self.new, "".join(map(paragraph, after)))
                reports = self.invisible_reports()
                for marks in (False, True):
                    self.assertEqual(self.section(reports["text", marks], "Prose"), ["--- OLD", "+++ NEW", *prose])
                    self.assertEqual(self.section(reports["text", marks], "Invisible changes"),
                                     [f"~ line 3: soft hyphen (U+00AD) {verb}"])
                    self.assertIn(f"### Invisible changes\n\n- `~` line 3\\: soft hyphen (U+00AD) {verb}\n\n",
                                  reports["markdown", marks])

    def test_an_invisible_edit_inside_moved_prose_is_explained(self) -> None:
        sections = {name: [f"Section {name} paragraph {k} talks about {fruit}." for k in range(1, 6)]
                    for name, fruit in (("A", "apples"), ("B", "bananas"), ("C", "cherries"))}
        moved = [line.replace(" bananas", "\u200b bananas") if "paragraph 2" in line else line
                 for line in sections["B"]]
        make_docx(self.old, "".join(map(paragraph, sections["A"] + sections["B"] + sections["C"])))
        make_docx(self.new, "".join(map(paragraph, sections["A"] + sections["C"] + moved)))
        reports = self.invisible_reports()
        # Paragraphs are separated by blank lines: B's second paragraph is new line 23.
        for marks, change in ((False, ["  - Section B paragraph 2 talks about bananas.",
                                       "  + Section B paragraph 2 talks about\u200b bananas."]),
                              (True, ["  ~ Section B paragraph 2 talks about{+⟨U+200B⟩+} bananas."])):
            self.assertEqual(self.section(reports["text", marks], "Moved prose"),
                             ["~ old lines 11–19 → new lines 21–29, 1 line changed:", *change])
            self.assertEqual(self.section(reports["text", marks], "Invisible changes"),
                             ["~ line 23: zero-width space (U+200B) added"])
            self.assertIn("### Invisible changes\n\n- `~` line 23\\: zero-width space (U+200B) added\n\n",
                          reports["markdown", marks])

    # Inputs, errors and side effects

    def test_missing_or_malformed_input_exits_2_with_no_report(self) -> None:
        make_docx(self.old, paragraph("Prose."))
        result = self.pilcrow("review", "old.docx", "absent.docx", code=2)
        self.assertEqual(result.stdout, b"")
        self.assertIn(b"error: absent.docx: ", result.stderr)
        (self.root / "broken.docx").write_bytes(b"not a zip")
        result = self.pilcrow("review", "old.docx", "broken.docx", code=2)
        self.assertEqual(result.stdout, b"")
        self.assertIn(b"error: broken.docx: ", result.stderr)
        self.assertNotIn(b"Traceback", result.stderr)
        self.pilcrow("review", "old.docx", code=2)

    def test_review_writes_nothing_and_ignores_scope(self) -> None:
        inputs = self.root / "inputs"
        make_docx(inputs / "a.tmp", paragraph("Before."))  # git difftool names: any extension
        make_docx(inputs / "b", paragraph("After."))
        before = tree(self.root)
        elsewhere = self.root / "cwd"
        elsewhere.mkdir()
        listing = tree(self.root)
        self.pilcrow("review", inputs / "a.tmp", inputs / "b", code=1, cwd=elsewhere)
        self.pilcrow("review", inputs / "a.tmp", inputs / "a.tmp", code=0, cwd=elsewhere)
        self.assertEqual(tree(self.root), listing)
        self.assertNotEqual(before, listing)  # only the cwd directory was added
        self.assertFalse(any(path.name == ".pilcrow" for path in self.root.rglob("*")))

    def test_output_is_deterministic_and_independent_of_file_names(self) -> None:
        make_docx(self.old, paragraph("One sentence."))
        make_docx(self.new, paragraph("Another sentence."), relationships=image_rel("rId5", "missing.png"))
        first = self.review()
        self.assertEqual(self.review(), first)
        shutil.copy(self.old, self.root / "x.docx")
        shutil.copy(self.new, self.root / "y.docx")
        renamed = self.pilcrow("review", "x.docx", "y.docx", code=1).stdout.decode("utf-8")
        self.assertEqual(renamed.split("\n", 1)[1], first.split("\n", 1)[1])

    def test_git_difftool_usage(self) -> None:
        if shutil.which("git") is None:
            self.skipTest("git is not installed")
        repo = self.root / "repo"
        repo.mkdir()

        def git(*args: str) -> subprocess.CompletedProcess[bytes]:
            return subprocess.run(["git", *args], cwd=repo, env=self.env, capture_output=True, timeout=60)
        for args in (("init", "-q"), ("config", "user.name", "Pilcrow Test"),
                     ("config", "user.email", "pilcrow@example.invalid"), ("config", "commit.gpgsign", "false")):
            self.assertEqual(git(*args).returncode, 0)
        make_docx(repo / "report.docx", paragraph("The cat sat."))
        git("add", "report.docx")
        self.assertEqual(git("commit", "-q", "-m", "first").returncode, 0)
        make_docx(repo / "report.docx", paragraph("The dog sat."))
        git("commit", "-q", "-am", "second")
        command = f'"{Path(sys.executable).as_posix()}" -m pilcrow review'
        result = git("difftool", "-y", "-x", command, "HEAD~1", "--", "report.docx")
        output = result.stdout.decode("utf-8")
        self.assertIn("-The cat sat.", output)
        self.assertIn("+The dog sat.", output)
        self.assertFalse((repo / ".pilcrow").exists())

    # Moved prose (issue #145)

    def sections_docx(self, path: Path, order: tuple[str, ...], edited: str | None = None) -> None:
        """A heading and two three-sentence paragraphs per section title; ``edited`` changes one word
        of the Methods section's second sentence ("thing" → "point")."""
        numbers = {"Introduction": 0, "Methods": 4, "Results": 6, "Discussion": 8}
        body = ""
        for title in order:
            body += paragraph(title, '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>')
            for k in range(2):
                said = f"It says thing number {numbers[title] + k} at some length."
                if title == "Methods" and k == 0 and edited:
                    said = said.replace("thing", edited)
                body += paragraph(f"{title} paragraph {k} begins. {said} {title} paragraph {k} ends.")
        styles = (f'<w:styles xmlns:w="{W_NS}"><w:style w:type="paragraph" w:styleId="Heading1">'
                  '<w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>')
        make_docx(path, body, extra={"word/styles.xml": styles},
                  relationships=f'<Relationship Id="styles" Type="{R}/styles" Target="styles.xml"/>')

    def test_swapped_sections_are_listed_as_moved_and_the_diff_is_unchanged(self) -> None:
        from pilcrow.extract import extract
        from pilcrow.review import prose_diff
        self.sections_docx(self.old, ("Introduction", "Methods", "Results", "Discussion"))
        self.sections_docx(self.new, ("Introduction", "Results", "Methods", "Discussion"))
        report = self.review(code=1)
        self.assertEqual(self.section(report, "Moved prose"),
                         ['~ old lines 11–19 → new lines 21–29, unchanged: "# Methods" … "Methods paragraph 1 ends."'])
        # The prose diff above it is the diff alone would print, and the section sits right after it.
        old, new = extract(self.old).prose, extract(self.new).prose
        blocks = report.split("\n\n")
        self.assertEqual(blocks[1], "\n".join(["Prose:", *prose_diff(old, new)]))
        self.assertTrue(blocks[2].startswith("Moved prose:\n"), report)
        self.assertEqual(sum(line.startswith("-") for line in prose_diff(old, new)[2:]), 10)
        marked = self.pilcrow("review", "--word-diff", "old.docx", "new.docx", code=1).stdout.decode("utf-8")
        self.assertEqual(marked.split("\n\n")[1], "\n".join(["Prose:", *prose_diff(old, new, marks=True)]))
        self.assertEqual(self.section(marked, "Moved prose"), self.section(report, "Moved prose"))

    def test_an_edit_inside_a_moved_section_is_shown(self) -> None:
        self.sections_docx(self.old, ("Introduction", "Methods", "Results", "Discussion"))
        self.sections_docx(self.new, ("Introduction", "Results", "Methods", "Discussion"), edited="point")
        reports = self.invisible_reports()  # text and Markdown, with and without --word-diff
        where = "~ old lines 11–19 → new lines 21–29, 1 line changed:"
        self.assertEqual(self.section(reports["text", False], "Moved prose"),
                         [where, "  - It says thing number 4 at some length.",
                          "  + It says point number 4 at some length."])
        self.assertEqual(self.section(reports["text", True], "Moved prose"),
                         [where, "  ~ It says [-thing-]{+point+} number 4 at some length."])
        self.assertIn("\n\n### Moved prose\n\n- `~` old lines 11–19 → new lines 21–29, 1 line changed\\:\n"
                      "  ```diff\n  - It says thing number 4 at some length.\n"
                      "  + It says point number 4 at some length.\n  ```\n\n### Coverage", reports["markdown", False])
        self.assertIn("  ```diff\n  ~ It says [-thing-]{+point+} number 4 at some length.\n  ```\n\n",
                      reports["markdown", True])

    def test_a_moved_paragraph_and_a_sentence_it_gained(self) -> None:
        moved = "The moved paragraph opens here. It closes here."
        rest = [f"Paragraph {k} stays put. It has a second sentence {k}." for k in range(3)]
        make_docx(self.old, "".join(map(paragraph, [moved, *rest])))
        make_docx(self.new, "".join(map(paragraph, [*rest, moved])))
        self.assertEqual(self.section(self.review(), "Moved prose"),
                         ['~ old lines 1–2 → new lines 10–11, unchanged: "The moved paragraph opens here." … '
                          '"It closes here."'])
        make_docx(self.new, "".join(map(paragraph, [*rest, moved.replace(" It", " It gained this. It")])))
        self.assertEqual(self.section(self.review(), "Moved prose"),
                         ["~ old lines 1–2 → new lines 10–12, 1 line changed:", "  + It gained this."])

    def test_no_moved_prose_without_an_unambiguous_move(self) -> None:
        rest = [f"Paragraph {k} stays put. It has a second sentence {k}." for k in range(3)]
        cases = {
            # One line is never enough to call a move.
            "one line": (["A single sentence moves.", *rest], [*rest, "A single sentence moves."]),
            # Boilerplate that occurs elsewhere could be either copy.
            "repeated text": (["Signed by both. Dated today.", *rest, "Signed by both. Dated today."],
                              [*rest, "Signed by both. Dated today.", "Signed by both. Dated today."]),
            # A paragraph that was mostly rewritten on the way is not the same paragraph.
            "mostly rewritten": (["Kept first. Old two. Old three. Old four. Kept last.", *rest],
                                 [*rest, "Kept first. New two. New three. New four. Kept last."]),
            # Edits that move nothing.
            "no move": ([*rest, "The end."], [rest[0], rest[2], "The end. Really."]),
        }
        for name, (old, new) in cases.items():
            with self.subTest(name):
                make_docx(self.old, "".join(map(paragraph, old)))
                make_docx(self.new, "".join(map(paragraph, new)))
                for marks in ([], ["--word-diff"]):
                    report = self.pilcrow("review", *marks, "old.docx", "new.docx", code=1).stdout.decode("utf-8")
                    self.assertNotIn("Moved prose", report)
                self.assertNotIn("Moved prose", self.review())


class RevisionReviewTests(unittest.TestCase):
    """`pilcrow review --rev`: the old side, or both, read from Git with read-only plumbing."""

    def setUp(self) -> None:
        if shutil.which("git") is None:
            self.skipTest("git is not installed")
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-review-rev-")
        self.addCleanup(self.temp.cleanup)
        base = Path(self.temp.name)
        self.repo = base / "repo"
        self.repo.mkdir()
        self.outside = base / "outside"  # not in any repository: GIT_CEILING_DIRECTORIES stops the search
        self.outside.mkdir()
        # An empty temporary directory for every process, to show nothing is written there.
        self.tmp = base / "tmp"
        self.tmp.mkdir()
        self.env = {**os.environ, "TMPDIR": str(self.tmp), "TEMP": str(self.tmp), "TMP": str(self.tmp),
                    "GIT_CEILING_DIRECTORIES": str(base)}
        self.env["PYTHONPATH"] = os.pathsep.join((str(PROJECT / "src"), self.env.get("PYTHONPATH", "")))
        # state() lists .git too, so stop the background maintenance and auto-gc that `git commit` can start
        # from creating or deleting files there while it is read (see work_tree() in tests/test_quickstart.py).
        for args in (("init", "-q"), ("config", "user.name", "Pilcrow Test"),
                     ("config", "user.email", "pilcrow@example.invalid"), ("config", "commit.gpgsign", "false"),
                     ("config", "maintenance.auto", "false"), ("config", "gc.auto", "0")):
            self.git(*args)

    def git(self, *args: str) -> str:
        result = subprocess.run(["git", *args], cwd=self.repo, env=self.env, capture_output=True, timeout=60)
        self.assertEqual(result.returncode, 0, result.stderr)
        return result.stdout.decode("utf-8")

    def commit(self, message: str) -> None:
        self.git("add", "-A")
        self.git("commit", "-q", "-m", message)

    def pilcrow(self, *args: str | Path, code: int, cwd: Path | None = None,
                limit: int | None = None) -> subprocess.CompletedProcess[bytes]:
        command = [sys.executable, "-m", "pilcrow"]
        if limit is not None:  # lower the package size limit in the child process
            command = [sys.executable, "-c", "import sys; import pilcrow.cli as cli; "
                       f"cli.MAX_PACKAGE_BYTES = {limit}; sys.exit(cli.main(sys.argv[1:]))"]
        result = subprocess.run([*command, *(str(arg) for arg in args)], cwd=cwd or self.repo, env=self.env,
                                capture_output=True, timeout=60)
        self.assertEqual(result.returncode, code, f"args={args!r}\nstdout={result.stdout!r}\nstderr={result.stderr!r}")
        return result

    def state(self) -> tuple[object, ...]:
        """The work tree, the index and the temporary directory, read without refreshing the index."""
        index = self.repo / ".git" / "index"
        status = subprocess.run(["git", "--no-optional-locks", "status", "--porcelain"], cwd=self.repo,
                                env=self.env, capture_output=True, timeout=60).stdout
        return tree(self.repo), index.stat().st_mtime_ns, status, tree(self.tmp)

    def threaded(self, path: Path, text: str, done: str) -> None:
        comments, ids = {"1": "Please check."}, {"1": "11111111"}
        body = paragraph(text) + f"<w:p>{start('1')}{run('A commented passage.')}{end('1')}</w:p>"
        make_docx(path, body,
                  extra={"word/comments.xml": comments_part(comments, ids),
                         "word/commentsExtended.xml": comments_extended(("11111111", None, done))},
                  relationships=COMMENTS_REL + COMMENTS_EXT_REL)

    def test_an_unchanged_work_tree_reports_no_changes(self) -> None:
        make_docx(self.repo / "report.docx", paragraph("A sentence."))
        self.commit("first")
        before = self.state()
        result = self.pilcrow("review", "--rev", "HEAD", "report.docx", code=0)
        self.assertEqual(result.stderr, b"")
        self.assertEqual(result.stdout.decode("utf-8"),
                         f"Review: HEAD:report.docx → report.docx\n\nProse: no changes\n\n{CAVEAT}\n")
        self.assertEqual(self.state(), before)

    def test_work_tree_edits_match_a_review_of_two_files(self) -> None:
        document = self.repo / "report.docx"
        self.threaded(document, "The cat sat. It was warm.", "0")
        self.commit("first")
        committed = Path(self.temp.name) / "old.docx"
        shutil.copy(document, committed)
        self.threaded(document, "The dog sat. It was warm.", "1")  # edit the prose and resolve the comment
        before = self.state()
        result = self.pilcrow("review", "--rev", "HEAD", "report.docx", code=1)
        self.assertEqual(self.state(), before)
        header, body = result.stdout.split(b"\n", 1)
        self.assertEqual(header.decode("utf-8"), "Review: HEAD:report.docx → report.docx")
        files = self.pilcrow("review", committed, "report.docx", code=1)
        self.assertEqual(body, files.stdout.split(b"\n", 1)[1])
        self.assertIn(b"-The cat sat.", body)
        self.assertIn(b"~ resolved comment by Ada", body)

    def test_two_revisions_ignore_the_work_tree(self) -> None:
        document = self.repo / "report.docx"
        make_docx(document, paragraph("The cat sat."))
        self.commit("first")
        make_docx(document, paragraph("The dog sat."))
        self.commit("second")
        make_docx(document, paragraph("An uncommitted edit."))
        before = self.state()
        report = self.pilcrow("review", "--rev", "HEAD~1", "--rev", "HEAD", "report.docx", code=1).stdout.decode("utf-8")
        self.assertTrue(report.startswith("Review: HEAD~1:report.docx → HEAD:report.docx\n\n"), report)
        self.assertIn("-The cat sat.", report)
        self.assertIn("+The dog sat.", report)
        self.assertNotIn("uncommitted", report)
        self.assertEqual(self.state(), before)
        # The work-tree file is not read at all, so it need not exist.
        document.unlink()
        self.pilcrow("review", "--rev", "HEAD", "--rev", "HEAD", "report.docx", code=0)
        branch = self.git("rev-parse", "--abbrev-ref", "HEAD").strip()
        self.git("checkout", "-q", "-b", "feature", "HEAD~1")
        report = self.pilcrow("review", "--rev", branch, "--rev", "feature", "report.docx", code=1).stdout.decode("utf-8")
        self.assertTrue(report.startswith(f"Review: {branch}:report.docx → feature:report.docx\n\n"), report)
        self.assertIn("-The dog sat.", report)

    def test_markdown_with_revisions(self) -> None:
        document = self.repo / "report.docx"
        make_docx(document, paragraph("The cat sat."))
        self.commit("first")
        make_docx(document, paragraph("The dog sat."))
        self.commit("second")
        before = self.state()
        for args, header in ((("--rev", "HEAD~1", "--rev", "HEAD"), "`HEAD~1:report.docx` → `HEAD:report.docx`"),
                             (("--rev", "HEAD~1"), "`HEAD~1:report.docx` → `report.docx`")):
            text = self.pilcrow("review", *args, "report.docx", code=1)
            result = self.pilcrow("review", "--format", "markdown", *args, "report.docx", code=1)
            self.assertEqual(result.stderr, b"")
            assert_same_report(self, text.stdout.decode("utf-8"), result.stdout.decode("utf-8"))
            self.assertTrue(result.stdout.decode("utf-8").startswith(f"## Review: {header}\n\n"), result.stdout)
        self.assertEqual(self.pilcrow("review", "--format", "markdown", "--rev", "HEAD", "report.docx", code=0).stdout,
                         f"## Review: `HEAD:report.docx` → `report.docx`\n\nProse: no changes\n\n{CAVEAT}\n".encode())
        # Errors print nothing on stdout, whatever the format.
        result = self.pilcrow("review", "--format", "markdown", "--rev", "no-such-rev", "report.docx", code=2)
        self.assertEqual(result.stdout, b"")
        self.assertEqual(self.state(), before)

    def test_word_diff_with_revisions(self) -> None:
        document = self.repo / "report.docx"
        make_docx(document, paragraph("The supplier shall deliver the goods. Payment is due on receipt."))
        self.commit("first")
        make_docx(document, paragraph("The supplier may deliver the goods. Payment is due on receipt."))
        self.commit("second")
        make_docx(document, paragraph("The supplier may deliver all the goods. Payment is due on receipt."))
        before = self.state()
        marked = {
            ("--rev", "HEAD"): "~ The supplier may deliver {+all +}the goods.",
            ("--rev", "HEAD~1"): "~ The supplier [-shall-]{+may+} deliver {+all +}the goods.",
            ("--rev", "HEAD~1", "--rev", "HEAD"): "~ The supplier [-shall-]{+may+} deliver the goods.",
        }
        for args, line in marked.items():
            with self.subTest(args=args):
                text = self.pilcrow("review", "--word-diff", *args, "report.docx", code=1).stdout.decode("utf-8")
                self.assertIn(f"\n@@ -1,2 +1,2 @@\n{line}\n Payment is due on receipt.\n\n", text)
                result = self.pilcrow("review", "--format", "markdown", "--word-diff", *args, "report.docx", code=1)
                self.assertEqual(result.stderr, b"")
                assert_same_report(self, text, result.stdout.decode("utf-8"))
                self.assertIn(f"```diff\n--- OLD\n+++ NEW\n@@ -1,2 +1,2 @@\n{line}\n", result.stdout.decode("utf-8"))
        self.pilcrow("review", "--word-diff", "--rev", "HEAD~1", "--rev", "HEAD~1", "report.docx", code=0)
        self.assertEqual(self.pilcrow("review", "--word-diff", "--rev", "no-such-rev", "report.docx", code=2).stdout, b"")
        self.assertEqual(self.state(), before)

    def test_two_revisions_need_no_folder_in_the_work_tree(self) -> None:
        # A later commit or a sparse checkout may have removed the document's folders.
        nested = Path("old notes") / "drafts" / "report.docx"
        make_docx(self.repo / nested, paragraph("The cat sat."))
        self.commit("first")
        make_docx(self.repo / nested, paragraph("The dog sat."))
        self.commit("second")
        shutil.rmtree(self.repo / "old notes")
        for path in (nested, self.repo / nested):
            with self.subTest(path=str(path)):
                report = self.pilcrow("review", "--rev", "HEAD~1", "--rev", "HEAD", path, code=1).stdout.decode("utf-8")
                self.assertTrue(report.startswith(f"Review: HEAD~1:{path} → HEAD:{path}\n\n"), report)
                self.assertIn("-The cat sat.", report)
                self.assertIn("+The dog sat.", report)
        result = self.pilcrow("review", "--rev", "HEAD", "--rev", "HEAD", Path("old notes") / "gone.docx", code=2)
        self.assertEqual(result.stdout, b"")
        self.assertIn(f"error: HEAD:{Path('old notes') / 'gone.docx'}: no such file at HEAD".encode(), result.stderr)

    def test_a_folder_now_symlinked_elsewhere_keeps_its_own_history(self) -> None:
        for relative in (Path("docs") / "report.docx", Path("docs") / "sub" / "report.docx"):
            make_docx(self.repo / relative, paragraph("The committed docs version."))
            make_docx(self.repo / "other" / relative.relative_to("docs"), paragraph("The other folder's version."))
        self.commit("first")
        shutil.rmtree(self.repo / "docs")
        try:
            (self.repo / "docs").symlink_to("other", target_is_directory=True)
        except OSError as exc:  # Windows without the symlink privilege
            self.skipTest(f"cannot create a symlink: {exc}")
        for path in (Path("docs") / "report.docx", Path("docs") / "sub" / "report.docx",
                     self.repo / "docs" / "sub" / "report.docx"):
            with self.subTest(path=str(path)):
                # Old: docs/... as committed. New: the working copy, read through the symlink.
                report = self.pilcrow("review", "--rev", "HEAD", path, code=1).stdout.decode("utf-8")
                self.assertIn("-The committed docs version.", report)
                self.assertIn("+The other folder's version.", report)

    def link(self, link: Path, target: Path | str) -> None:
        try:
            link.symlink_to(target, target_is_directory=True)
        except OSError as exc:  # Windows without the symlink privilege
            self.skipTest(f"cannot create a symlink: {exc}")

    def test_a_folder_now_symlinked_to_the_top_keeps_its_own_history(self) -> None:
        for relative in (Path("report.docx"), Path("sub") / "report.docx"):
            make_docx(self.repo / relative, paragraph("The root file's version."))
            make_docx(self.repo / "docs" / relative, paragraph("The committed docs version."))
        self.commit("first")
        for relative in (Path("report.docx"), Path("sub") / "report.docx"):
            make_docx(self.repo / "docs" / relative, paragraph("The second docs version."))
        self.commit("second")
        shutil.rmtree(self.repo / "docs")
        self.link(self.repo / "docs", ".")
        before = self.state()
        for path in (Path("docs") / "report.docx", Path("docs") / "sub" / "report.docx",
                     self.repo / "docs" / "report.docx", self.repo / "docs" / "sub" / "report.docx"):
            with self.subTest(path=str(path)):
                # Old: docs/... as committed, not the root file the link now leads to. New: the working copy.
                report = self.pilcrow("review", "--rev", "HEAD", path, code=1).stdout.decode("utf-8")
                self.assertIn("-The second docs version.", report)
                self.assertIn("+The root file's version.", report)
                # Both sides from Git read docs/..., not the root file.
                self.pilcrow("review", "--rev", "HEAD", "--rev", "HEAD", path, code=0)
                report = self.pilcrow("review", "--rev", "HEAD~1", "--rev", "HEAD", path, code=1).stdout.decode("utf-8")
                self.assertIn("-The committed docs version.", report)
                self.assertIn("+The second docs version.", report)
                self.assertNotIn("root file", report)
        self.assertEqual(self.state(), before)

    def test_a_folder_now_symlinked_outside_any_repository_keeps_its_own_history(self) -> None:
        for relative in (Path("report.docx"), Path("sub") / "report.docx"):
            make_docx(self.repo / "docs" / relative, paragraph("The committed docs version."))
            make_docx(self.outside / "docs" / relative, paragraph("The outside folder's version."))
        self.commit("first")
        shutil.rmtree(self.repo / "docs")
        self.link(self.repo / "docs", self.outside / "docs")
        before = self.state()
        for path in (Path("docs") / "report.docx", Path("docs") / "sub" / "report.docx",
                     self.repo / "docs" / "report.docx", self.repo / "docs" / "sub" / "report.docx"):
            with self.subTest(path=str(path)):
                report = self.pilcrow("review", "--rev", "HEAD", path, code=1).stdout.decode("utf-8")
                self.assertIn("-The committed docs version.", report)
                self.assertIn("+The outside folder's version.", report)
                self.pilcrow("review", "--rev", "HEAD", "--rev", "HEAD", path, code=0)
        self.assertEqual(self.state(), before)

    def test_symlinks_above_the_repository_are_followed(self) -> None:
        base = Path(self.temp.name)
        make_docx(self.repo / "report.docx", paragraph("The cat sat."))
        make_docx(self.repo / "docs" / "report.docx", paragraph("The committed docs version."))
        self.commit("first")
        make_docx(self.repo / "report.docx", paragraph("The dog sat."))
        shutil.rmtree(self.repo / "docs")
        self.link(self.repo / "docs", ".")
        self.link(base / "alias", base)
        # A checkout reached through a link from inside another repository, such as a home folder kept in Git.
        home = base / "home"
        home.mkdir()
        subprocess.run(["git", "init", "-q", str(home)], env=self.env, capture_output=True, timeout=60, check=True)
        self.link(home / "code", base)
        before = self.state()
        for top in (base / "alias" / "repo", home / "code" / "repo"):
            with self.subTest(top=str(top)):
                report = self.pilcrow("review", "--rev", "HEAD", top / "report.docx", cwd=self.outside,
                                      code=1).stdout.decode("utf-8")
                self.assertIn("-The cat sat.", report)
                self.assertIn("+The dog sat.", report)
                # A link inside the repository is still not followed when its top is reached through one.
                report = self.pilcrow("review", "--rev", "HEAD", top / "docs" / "report.docx", cwd=self.outside,
                                      code=1).stdout.decode("utf-8")
                self.assertIn("-The committed docs version.", report)
                self.assertIn("+The dog sat.", report)
        self.assertEqual(self.state(), before)

    def test_subdirectories_spaces_and_unicode(self) -> None:
        folder = self.repo / "drafts and notes" / "İstanbul"
        document = folder / "résumé final.docx"
        make_docx(document, paragraph("Old wording."))
        make_docx(self.repo / "résumé final.docx", paragraph("A different file at the top."))
        self.commit("first")
        make_docx(document, paragraph("New wording."))
        relative = Path("drafts and notes") / "İstanbul" / "résumé final.docx"
        for cwd, path in ((self.repo, relative), (folder, Path("résumé final.docx")),
                          (folder.parent, Path("İstanbul") / "résumé final.docx"),
                          (self.outside, document)):
            with self.subTest(cwd=cwd.name, path=str(path)):
                report = self.pilcrow("review", "--rev", "HEAD", path, cwd=cwd, code=1).stdout.decode("utf-8")
                self.assertTrue(report.startswith(f"Review: HEAD:{path} → {path}\n\n"), report)
                self.assertIn("-Old wording.", report)
                self.assertIn("+New wording.", report)
        # From a subdirectory, a bare name means the file there, not the one at the top of the repository.
        self.pilcrow("review", "--rev", "HEAD", "--rev", "HEAD", "résumé final.docx", cwd=folder, code=0)
        report = self.pilcrow("review", "--rev", "HEAD", "résumé final.docx", cwd=folder, code=1).stdout
        self.assertNotIn(b"A different file", report)

    def test_errors_name_the_input_print_no_report_and_write_nothing(self) -> None:
        document = self.repo / "report.docx"
        make_docx(document, paragraph("First."))
        self.commit("first")
        make_docx(self.repo / "added.docx", paragraph("Added later."))
        (self.repo / "folder.docx").mkdir()
        make_docx(self.repo / "folder.docx" / "inner.docx", paragraph("Inside."))
        self.commit("second")
        shutil.copy(document, self.outside / "report.docx")
        size = int(self.git("cat-file", "-s", "HEAD:report.docx"))
        before = self.state()
        cases: list[tuple[tuple[str, ...], Path, int | None, bytes]] = [
            (("--rev", "HEAD", "report.docx"), self.outside, None, b"error: HEAD:report.docx: not a git repository"),
            (("--rev", "no-such-revision", "report.docx"), self.repo, None,
             b"error: no-such-revision:report.docx: unknown revision"),
            (("--rev", "HEAD~1", "added.docx"), self.repo, None, b"error: HEAD~1:added.docx: no such file at HEAD~1"),
            (("--rev", "HEAD", "folder.docx"), self.repo, None, b"error: HEAD:folder.docx: not a file at HEAD"),
            (("--rev", "HEAD", "--rev", "HEAD", "."), self.repo, None, b"error: HEAD:.: expected the path of a file"),
            (("--rev", "HEAD", "--rev", "HEAD", self.repo.anchor), self.repo, None,
             f"error: HEAD:{self.repo.anchor}: expected the path of a file".encode()),
            (("--rev", "HEAD", "."), self.repo, None, b"error: HEAD:.: expected the path of a file"),
            (("--rev=-c", "report.docx"), self.repo, None, b'error: -c:report.docx: a revision must not start with "-"'),
            (("--rev=--output=x", "report.docx"), self.repo, None, b"error: --output=x:report.docx: a revision must"),
            (("--rev", "HEAD", "report.docx"), self.repo, size - 1,
             f"error: HEAD:report.docx: file is {size} bytes at HEAD; the safety limit is {size - 1} bytes".encode()),
            (("--rev", "HEAD", "report.docx", "report.docx"), self.repo, None, b"--rev takes one PATH, not 2"),
            (("--rev", "HEAD", "--rev", "HEAD", "--rev", "HEAD", "report.docx"), self.repo, None,
             b"give --rev at most twice"),
        ]
        for args, cwd, limit, message in cases:
            with self.subTest(args=args, limit=limit):
                result = self.pilcrow("review", *args, cwd=cwd, limit=limit, code=2)
                self.assertEqual(result.stdout, b"")
                self.assertIn(message, result.stderr)
                self.assertNotIn(b"Traceback", result.stderr)
                self.assertEqual(self.state(), before)
        self.assertFalse((self.repo / "x").exists())
        # A malformed committed DOCX is an error too, with the same label.
        (self.repo / "broken.docx").write_bytes(b"not a zip")
        self.commit("third")
        result = self.pilcrow("review", "--rev", "HEAD", "--rev", "HEAD", "broken.docx", code=2)
        self.assertEqual(result.stdout, b"")
        self.assertIn(b"error: HEAD:broken.docx: cannot read DOCX", result.stderr)
        # The limit is on the committed blob's size: a blob exactly at the limit still reads.
        self.pilcrow("review", "--rev", "HEAD", "report.docx", limit=size, code=0)

    def forked(self) -> str:
        """A default branch and a branch "feature" that edits report.docx; then the default branch edits it too.

        Returns the default branch's name; feature is checked out.
        """
        document = self.repo / "report.docx"
        make_docx(document, paragraph("The cat sat.") + paragraph("It was warm."))
        self.commit("first")
        branch = self.git("rev-parse", "--abbrev-ref", "HEAD").strip()
        self.git("checkout", "-q", "-b", "feature")
        make_docx(document, paragraph("The dog sat.") + paragraph("It was warm."))
        self.commit("feature")
        self.git("checkout", "-q", branch)
        make_docx(document, paragraph("The cat sat.") + paragraph("It was cold."))
        self.commit("main edit")
        self.git("checkout", "-q", "feature")
        return branch

    def test_a_two_dot_range_with_one_path_is_two_revisions(self) -> None:
        branch = self.forked()
        make_docx(self.repo / "report.docx", paragraph("An uncommitted edit."))
        before = self.state()
        for flags in ((), ("--format", "markdown"), ("--word-diff",)):
            with self.subTest(flags=flags):
                expected = self.pilcrow("review", *flags, "--rev", branch, "--rev", "feature", "report.docx", code=1)
                result = self.pilcrow("review", *flags, "--rev", f"{branch}..feature", "report.docx", code=1)
                self.assertEqual(result.stdout, expected.stdout)
                self.assertEqual(result.stderr, b"")
        report = self.pilcrow("review", "--rev", f"{branch}..feature", "report.docx", code=1).stdout.decode("utf-8")
        self.assertTrue(report.startswith(f"Review: {branch}:report.docx → feature:report.docx\n\n"), report)
        self.assertIn("-It was cold.", report)  # the default branch's own edit, reversed
        self.assertNotIn("uncommitted", report)
        # An empty side is HEAD, not the work tree, as in git diff.
        for spelling, expanded in ((f"{branch}..", (branch, "HEAD")), (f"..{branch}", ("HEAD", branch))):
            with self.subTest(spelling=spelling):
                result = self.pilcrow("review", "--rev", spelling, "report.docx", code=1)
                self.assertEqual(result.stdout, self.pilcrow("review", "--rev", expanded[0], "--rev", expanded[1],
                                                             "report.docx", code=1).stdout)
        self.assertEqual(self.state(), before)

    def test_a_three_dot_range_with_one_path_compares_from_the_merge_base(self) -> None:
        branch = self.forked()
        short = self.git("rev-parse", "--short", self.git("merge-base", branch, "feature").strip()).strip()
        before = self.state()
        report = self.pilcrow("review", "--rev", f"{branch}...feature", "report.docx", code=1).stdout.decode("utf-8")
        self.assertTrue(report.startswith(f"Review: {short}:report.docx → feature:report.docx\n\n"), report)
        self.assertIn("-The cat sat.", report)
        self.assertIn("+The dog sat.", report)
        self.assertNotIn("cold", report)  # edited only on the default branch
        # The same report as naming the merge base and the branch outright.
        expected = self.pilcrow("review", "--rev", short, "--rev", "feature", "report.docx", code=1)
        self.assertEqual(report.encode("utf-8"), expected.stdout)
        for spelling, header in ((f"{branch}...", f"Review: {short}:report.docx → HEAD:report.docx\n"),
                                 (f"...{branch}", f"Review: {short}:report.docx → {branch}:report.docx\n")):
            with self.subTest(spelling=spelling):
                report = self.pilcrow("review", "--rev", spelling, "report.docx", code=1).stdout.decode("utf-8")
                self.assertTrue(report.startswith(header), report)
        report = self.pilcrow("review", "--rev", f"...{branch}", "report.docx", code=1).stdout.decode("utf-8")
        self.assertIn("+It was cold.", report)
        self.assertNotIn("dog", report)
        markdown = self.pilcrow("review", "--format", "markdown", "--rev", f"{branch}...feature", "report.docx", code=1)
        self.assertTrue(markdown.stdout.startswith(
            f"## Review: `{short}:report.docx` → `feature:report.docx`\n".encode()), markdown.stdout)
        self.assertEqual(self.state(), before)

    def test_a_range_resolves_in_the_repository_holding_the_path(self) -> None:
        nested = self.repo / "sub"
        nested.mkdir()
        (self.repo / ".gitignore").write_text("sub/\n", encoding="utf-8")
        self.commit("outer")
        git = ["git", "-C", str(nested)]
        for args in (("init", "-q", "-b", "base"), ("config", "user.name", "Pilcrow Test"),
                     ("config", "user.email", "pilcrow@example.invalid"), ("config", "commit.gpgsign", "false"),
                     ("config", "maintenance.auto", "false"), ("config", "gc.auto", "0")):
            subprocess.run([*git, *args], env=self.env, check=True, capture_output=True, timeout=60)
        document = nested / "inner.docx"

        def commit(text: str) -> None:
            make_docx(document, paragraph(text))
            subprocess.run([*git, "add", "-A"], env=self.env, check=True, capture_output=True, timeout=60)
            subprocess.run([*git, "commit", "-q", "-m", text], env=self.env, check=True, capture_output=True, timeout=60)

        commit("Inner first.")
        subprocess.run([*git, "checkout", "-q", "-b", "topic"], env=self.env, check=True, capture_output=True, timeout=60)
        commit("Inner topic.")
        before = self.state()
        # "base" and "topic" exist only in the nested repository; Git runs where the path lives.
        result = self.pilcrow("review", "--rev", "base...topic", Path("sub", "inner.docx"), code=1)
        self.assertEqual(result.stderr, b"")
        self.assertIn(b"-Inner first.", result.stdout)
        self.assertIn(b"+Inner topic.", result.stdout)
        self.assertEqual(self.state(), before)

    def test_range_errors_with_one_path_name_the_side(self) -> None:
        branch = self.forked()
        self.git("checkout", "-q", "--orphan", "lonely")
        self.commit("unrelated")
        self.git("checkout", "-q", "feature")
        make_docx(self.repo / "added.docx", paragraph("Added on feature."))
        self.commit("added")
        before = self.state()
        cases: list[tuple[tuple[str, ...], Path, bytes]] = [
            (("--rev", "nope..feature", "report.docx"), self.repo,
             b"error: unknown revision 'nope' (in 'nope..feature')\n"),
            (("--rev", f"{branch}...nope", "report.docx"), self.repo,
             f"error: unknown revision 'nope' (in '{branch}...nope')\n".encode()),
            (("--rev=-c...feature", "report.docx"), self.repo,
             b'error: -c: a revision must not start with "-" (in \'-c...feature\')\n'),
            (("--rev", f"{branch}...lonely", "report.docx"), self.repo,
             f"error: {branch} and lonely have no common ancestor (in '{branch}...lonely')\n".encode()),
            (("--rev", f"{branch}..feature", "added.docx"), self.repo,
             f"error: {branch}:added.docx: no such file at {branch}\n".encode()),
            (("--rev", "HEAD~1..HEAD", "report.docx"), self.outside, b"error: not a git repository"),
            (("--rev", "HEAD~1..HEAD", "."), self.repo, b"error: expected the path of a file\n"),
        ]
        for args, cwd, message in cases:
            with self.subTest(args=args):
                result = self.pilcrow("review", *args, cwd=cwd, code=2)
                self.assertEqual(result.stdout, b"")
                stderr = result.stderr.replace(b"\r\n", b"\n")  # stderr is a text stream: CRLF on Windows
                self.assertTrue(stderr.startswith(message), stderr)
                self.assertNotIn(b"Traceback", result.stderr)
        # A three-dot side with no such file names the merge base by its short ID.
        short = self.git("rev-parse", "--short", self.git("merge-base", branch, "feature").strip()).strip()
        result = self.pilcrow("review", "--rev", f"{branch}...feature", "added.docx", code=2)
        self.assertEqual(result.stderr.replace(b"\r\n", b"\n"),
                         f"error: {short}:added.docx: no such file at {short}\n".encode())
        self.assertEqual(self.state(), before)


if __name__ == "__main__":
    unittest.main()


class MarkdownEscapingTests(unittest.TestCase):
    """The helpers that keep document text literal in a Markdown report."""

    def test_escape_renders_literally_on_one_line(self) -> None:
        from pilcrow.review import escape
        self.assertEqual(escape("a\nb\r\nc\rd"), "a b c d")
        self.assertEqual(escape("- item"), "\\- item")
        self.assertEqual(escape("+ item"), "\\+ item")
        self.assertEqual(escape("12. item"), "12\\. item")
        self.assertEqual(escape("3) item"), "3\\) item")
        self.assertEqual(escape("=== x"), "\\=== x")
        self.assertEqual(escape("> quote"), "&gt; quote")
        self.assertEqual(escape("<b>&copy;"), "&lt;b&gt;&amp;copy;")
        self.assertEqual(escape("$x$ ~~s~~ _u_"), "\\$x\\$ \\~\\~s\\~\\~ \\_u\\_")
        self.assertEqual(escape("see www.example.invalid or a@b.invalid"),
                         "see www\\.example.invalid or a\\@b.invalid")
        # GFM links a "www." at the start or after whitespace, "*", "_", "~" or "(", in any case;
        # "_" is a word character, so a word boundary alone missed it.
        for raw, escaped in (("see _www.example.invalid", "see \\_www\\.example.invalid"),
                             ("a_b_www.x.invalid", "a\\_b\\_www\\.x.invalid"),
                             ("*www.a.invalid", "\\*www\\.a.invalid"),
                             ("~www.a.invalid", "\\~www\\.a.invalid"),
                             ("(www.a.invalid", "(www\\.a.invalid"),
                             ("www.a.invalid", "www\\.a.invalid"),
                             ("see WWW.a.invalid and _Www.b.invalid", "see WWW\\.a.invalid and \\_Www\\.b.invalid")):
            self.assertEqual(escape(raw), escaped)
        # GFM links no "www." straight after a letter or digit, so it stays as it was.
        self.assertEqual(escape("awww.example.invalid 3www.x.invalid"), "awww.example.invalid 3www.x.invalid")
        self.assertEqual(escape("back\\slash"), "back\\\\slash")
        self.assertEqual(escape("plain words, 1.5 (ok)"), "plain words, 1.5 (ok)")

    def test_code_spans_outrun_backticks_inside(self) -> None:
        from pilcrow.review import code
        self.assertEqual(code("plain.docx"), "`plain.docx`")
        self.assertEqual(code("a`b"), "``a`b``")
        self.assertEqual(code("`a``"), "``` `a`` ```")
        self.assertEqual(code(" padded "), "`  padded  `")
        self.assertEqual(code("two\nlines"), "`two lines`")


def unmark(line: str, side: str) -> str:
    """The old (``side`` "old") or new line a marked line was made from.

    Inside a mark, each ⟨U+XXXX⟩ is read as its character (see ``word_marks``).
    """
    def inside(match: re.Match[str]) -> str:
        return re.sub(r"⟨U\+([0-9A-F]{4,6})⟩", lambda m: chr(int(m[1], 16)), match[1])
    if side == "old":
        return re.sub(r"\[-(.*?)-\]", inside, re.sub(r"\{\+.*?\+\}", "", line, flags=re.S), flags=re.S)
    return re.sub(r"\{\+(.*?)\+\}", inside, re.sub(r"\[-.*?-\]", "", line, flags=re.S), flags=re.S)


class WordMarksTests(unittest.TestCase):
    """The word marks of `pilcrow review --word-diff`, and when lines are not paired."""

    def assert_round_trip(self, old: str, new: str) -> str:
        from pilcrow.review import word_marks
        marked = word_marks(old, new)
        self.assertEqual(unmark(marked, "old"), old, marked)
        self.assertEqual(unmark(marked, "new"), new, marked)
        return marked

    def test_marks(self) -> None:
        cases = {
            ("The supplier shall deliver the goods within 30 days.", "The supplier may deliver the goods within 60 days."):
                "The supplier [-shall-]{+may+} deliver the goods within [-30-]{+60+} days.",
            # Changes separated only by whitespace are one mark.
            ("The supplier shall deliver the goods.", "The supplier may send the goods."):
                "The supplier [-shall deliver-]{+may send+} the goods.",
            ("Pay 1,000.50 EUR, net.", "Pay 1,200.50 USD; net!"): "Pay 1,[-000-]{+200+}.50 [-EUR,-]{+USD;+} net[-.-]{+!+}",
            ("the the cat sat", "the cat sat"): "the [-the -]cat sat",
            # An added or removed word keeps its following space inside the mark, wherever it is.
            ("deliver the goods", "deliver all the goods"): "deliver {+all +}the goods",
            ("a b c d", "a c d"): "a [-b -]c d",
            ("Die Größe ist groß.", "Die Größe ist klein."): "Die Größe ist [-groß-]{+klein+}.",
            ("a  b", "a b"): "a[-  -]{+ +}b",
            ("end", "end now"): "end{+ now+}",
            ("", "added"): "{+added+}",
        }
        for (old, new), expected in cases.items():
            with self.subTest(old=old, new=new):
                self.assertEqual(self.assert_round_trip(old, new), expected)

    def test_round_trip(self) -> None:
        pairs = [
            ("He said: “No.” (See §3.)", "She said: “Yes!” (See §4.)"),
            ("10 apples, 20 pears, 30 plums.", "10 apples, 25 pears, 30 plums and figs."),
            ("very very very good", "very good very very"),
            ("Ünïcödé café naïve 東京 test", "Unicode café naive 京都 test"),
            ("tabs\tand  spaces ", " tabs and\tspaces"),
            ("Brackets [ ] { } + - stay.", "Brackets [ ] { } - + stay."),
            ("x-", "x--"), ("{x", "{{x"), ("[", "[["), ("-", "+"), ("", ""), ("a", ""),
        ]
        for old, new in pairs:
            with self.subTest(old=old, new=new):
                self.assert_round_trip(old, new)
        pieces = ["the", "cat", "Größe", "42", "3.5", " ", "  ", "\t", ",", ".", "-", "+", "[", "]", "{", "}",
                  "“", "é", "_", "x", "東京", "日", "です", "カタカナ", "。", "、", "본", "계약은"]
        rng = random.Random(43)
        for _ in range(2000):
            old = "".join(rng.choice(pieces) for _ in range(rng.randrange(12)))
            new = list(old)
            for _ in range(rng.randrange(4)):
                at = rng.randrange(len(new) + 1)
                new[at:at + rng.randrange(3)] = rng.choice(pieces)
            new_line = "".join(new)
            if any(mark in line for line in (old, new_line) for mark in ("[-", "-]", "{+", "+}")):
                continue  # never paired, so never marked
            self.assert_round_trip(old, new_line)

    def test_chinese_and_japanese_marks(self) -> None:
        """Issue #126: each Han ideograph and kana is its own token, so a one-character edit marks one character."""
        cases = {
            ("我们明天去北京开会。", "我们后天去北京开会。"): "我们[-明-]{+后+}天去北京开会。",
            ("今日は良い天気です。", "今日は悪い天気です。"): "今日は[-良-]{+悪+}い天気です。",
            ("真ん中の文は短いです。", "真ん中の文は長いです。"): "真ん中の文は[-短-]{+長+}いです。",
            # Adjacent changed characters are one mark, not alternating single characters.
            ("我们明天去北京开会。", "我们后日去北京开会。"): "我们[-明天-]{+后日+}去北京开会。",
            ("カタカナの文", "ひらがなの文"): "[-カタカナ-]{+ひらがな+}の文",
            ("ﾃｽﾄ結果", "ﾃｷｽﾄ結果"): "ﾃ{+ｷ+}ｽﾄ結果",
            ("人々が来た", "人々は来た"): "人々[-が-]{+は+}来た",
            # Latin words and numbers inside CJK text stay whole.
            ("会議は3月12日にTokyoで", "会議は3月13日にTokyoで"): "会議は3月[-12-]{+13+}日にTokyoで",
            ("会議はTokyoで", "会議はOsakaで"): "会議は[-Tokyo-]{+Osaka+}で",
            # Korean puts spaces between words, so its words stay whole.
            ("본 계약은 2026년 1월 1일에 시작한다.", "본 계약은 2027년 1월 1일에 시작한다."):
                "본 계약은 [-2026년-]{+2027년+} 1월 1일에 시작한다.",
        }
        for (old, new), expected in cases.items():
            with self.subTest(old=old, new=new):
                self.assertEqual(self.assert_round_trip(old, new), expected)

    def test_tokens_without_chinese_or_japanese_are_unchanged(self) -> None:
        """Text with no Han or kana gives exactly the tokens of the rule before issue #126."""
        from pilcrow.review import WORD_MARKS, tokens
        before = re.compile(r"\w+|\s+|[^\w\s]")
        self.assertEqual(tokens("東京2026年"), ["東", "京", "2026", "年"])
        self.assertEqual(tokens("𠮷野家・ｶﾀｶﾅ"), ["𠮷", "野", "家", "・", "ｶ", "ﾀ", "ｶ", "ﾅ"])
        cjk = re.compile("[\u3005-\u3007\u3040-\u30ff\u31f0-\u31ff\u3400-\u4dbf\u4e00-\u9fff"
                         "\uf900-\ufaff\uff66-\uff9f\U00020000-\U000323af]")
        marks = re.compile(f"[{WORD_MARKS}]")
        alphabet = ("abcXYZ_09éßÄ \t\n.,;:!?-+[]{}()“”«»…|/\\@#$%^&*~`'\"" "αβγ абв שלום عربي हिन्दी ไทย 한국어"
                    "\u0301\u200b\u00a0①²½ⅫＡＢＣ１２３！？　ㄱㅏ")
        rng = random.Random(126)
        for _ in range(600):
            # Mostly from the alphabet, sometimes any code point outside the CJK ranges; without
            # the combining marks and joiners that issue #130 keeps inside their word.
            chars = [rng.choice(alphabet) if rng.random() < 0.9 else chr(rng.randrange(0x110000))
                     for _ in range(rng.randrange(40))]
            line = "".join(c for c in chars if not cjk.match(c) and not marks.match(c)
                           and not 0xD800 <= ord(c) <= 0xDFFF)
            with self.subTest(line=line):
                self.assertEqual(tokens(line), before.findall(line))

    def test_chinese_and_japanese_lines_without_punctuation_pair(self) -> None:
        """A short heading or table cell with one changed character pairs, instead of showing whole lines."""
        from pilcrow.review import pairable, paired
        self.assertTrue(pairable("第一章 概要", "第二章 概要"))
        self.assertTrue(pairable("売上高の推移", "売上高の予測"))
        self.assertTrue(pairable("| 東京 | 本社 |", "| 東京 | 支社 |"))
        self.assertEqual(paired(["# 売上高の推移"], ["# 売上高の予測"]), ["~ # 売上高の[-推移-]{+予測+}"])
        self.assertEqual(paired(["| 東京 | 本社 |"], ["| 東京 | 支社 |"]), ["~ | 東京 | [-本-]{+支+}社 |"])
        # Unrelated lines still do not pair.
        self.assertFalse(pairable("売上高の推移", "会議の議事録"))
        self.assertFalse(pairable("본 계약은", "이 문서는"))

    def test_the_cap_counts_chinese_and_japanese_characters(self) -> None:
        """A Chinese or Japanese line longer than MAX_WORD_TOKENS characters is shown as whole lines, quickly."""
        from pilcrow.review import MAX_WORD_TOKENS, pairable, paired, word_marks
        at_cap = "あ" * MAX_WORD_TOKENS
        self.assertTrue(pairable(at_cap, at_cap[:-1] + "い"))
        rng = random.Random(1260)
        kana = [chr(c) for c in range(0x3041, 0x3097)] + [chr(c) for c in range(0x4E00, 0x4E00 + 500)]
        old = "".join(rng.choice(kana) for _ in range(300))
        new = old[:150] + "変" + old[151:]
        start = time.perf_counter()
        self.assertFalse(pairable(old, new))
        self.assertIsNone(paired([old], [new]))
        self.assertLess(time.perf_counter() - start, 1)
        start = time.perf_counter()
        marked = self.assert_round_trip(old, new)
        self.assertLess(time.perf_counter() - start, 1)
        self.assertEqual(marked.count("[-"), 1)
        self.assertEqual(word_marks(old, new).count("{+"), 1)

    def test_marks_and_joiners_stay_in_their_word(self) -> None:
        """Issue #130: vowel signs, diacritics and joiners belong to their word, so an edit marks whole words."""
        cases = {
            ("हिन्दी भाषा", "हिंदी भाषा"): "[-हिन्दी-]{+हिंदी+} भाषा",
            ("मेरी किताब यहाँ है।", "मेरी किताबें यहाँ है।"): "मेरी [-किताब-]{+किताबें+} यहाँ है।",
            ("কলকাতা শহর", "কোলকাতা শহর"): "[-কলকাতা-]{+কোলকাতা+} শহর",
            ("كَتَبَ الولد", "كُتِبَ الولد"): "[-كَتَبَ-]{+كُتِبَ+} الولد",
            ("שָׁלוֹם עולם", "שְׁלוֹם עולם"): "[-שָׁלוֹם-]{+שְׁלוֹם+} עולם",
            # The zero-width non-joiner inside a Persian word does not split it.
            ("می\u200cخواهم بروم", "می\u200cخواستم بروم"): "[-می\u200cخواهم-]{+می\u200cخواستم+} بروم",
            # A decomposed é (e + U+0301) is one word with its accent; it still differs from "e".
            ("cafe\u0301 noir", "cafe noir"): "[-cafe\u0301-]{+cafe+} noir",
            # Thai, Lao, Khmer and Myanmar runs are one word up to the next space or punctuation mark.
            ("ពិភពលោក ល្អ", "ពិភពលោក ល្អណាស់"): "ពិភពលោក [-ល្អ-]{+ល្អណាស់+}",
            ("ภาษาไทย ดี", "ภาษาลาว ดี"): "[-ภาษาไทย-]{+ภาษาลาว+} ดี",
            # A kana keeps its combining voiced sound mark, and is still its own token.
            ("か\u3099き", "か\u309aき"): "[-か\u3099-]{+か\u309a+}き",
        }
        from pilcrow.review import WORD_MARKS
        # A combining mark or joiner right after a bracket, or right before an opening one,
        # would be a word split at a mark.
        split = re.compile(rf"(?:\[-|\{{\+|-\]|\+\}})[{WORD_MARKS}]|[{WORD_MARKS}](?:\[-|\{{\+)")
        for (old, new), expected in cases.items():
            with self.subTest(old=old, new=new):
                marked = self.assert_round_trip(old, new)
                self.assertEqual(marked, expected)
                self.assertIsNone(split.search(marked), marked)

    def test_word_tokens_with_marks(self) -> None:
        from pilcrow.review import tokens
        self.assertEqual(tokens("हिन्दी भाषा"), ["हिन्दी", " ", "भाषा"])
        self.assertEqual(tokens("می\u200cخواهم"), ["می\u200cخواهم"])
        self.assertEqual(tokens("東\U000e0100京か\u3099"), ["東\U000e0100", "京", "か\u3099"])
        # A mark with no word character before it stays its own token, one per mark.
        self.assertEqual(tokens("\u0301a"), ["\u0301", "a"])
        self.assertEqual(tokens("x \u0301\u0302."), ["x", " ", "\u0301", "\u0302", "."])
        self.assertEqual(tokens("(\u0901)"), ["(", "\u0901", ")"])
        # A joiner between emoji is not inside a word.
        self.assertEqual(tokens("👩\u200d💻 ok\u200d"), ["👩", "\u200d", "💻", " ", "ok\u200d"])
        # A word is one token for the cap, however many marks it has.
        self.assertEqual(len(tokens("किताबें")), 1)

    def test_round_trip_with_marks(self) -> None:
        """word_marks round-trips text mixing marks, joiners, CJK, Latin, digits, spaces and punctuation."""
        pieces = ["\u0301", "\u0308", "\u093f", "\u094d", "\u0902", "\u064e", "\u05b8", "\u17d2", "\u0e34",
                  "\u3099", "\u20dd", "\ufe0f", "\U000e0100", "\u200c", "\u200d",
                  "a", "e", "cat", "क", "त", "ब", "हिन्दी", "ك", "ש", "ល", "ไทย", "東", "か", "42", "_",
                  " ", "  ", "\t", ",", ".", "।", "-", "+", "[", "{", "(", "👩"]
        rng = random.Random(130)
        for _ in range(600):
            old = "".join(rng.choice(pieces) for _ in range(rng.randrange(14)))
            new = list(old)
            for _ in range(rng.randrange(4)):
                at = rng.randrange(len(new) + 1)
                new[at:at + rng.randrange(3)] = rng.choice(pieces)
            new_line = "".join(new)
            if any(mark in line for line in (old, new_line) for mark in ("[-", "-]", "{+", "+}")):
                continue  # never paired, so never marked
            with self.subTest(old=old, new=new_line):
                self.assert_round_trip(old, new_line)

    def test_tokens_without_marks_are_unchanged(self) -> None:
        """Text without a combining mark or joiner gives exactly the tokens of the rule before issue #130."""
        from pilcrow.review import CJK, WORD_MARKS, tokens
        before = re.compile(rf"[{CJK}]|[^\W{CJK}]+|\s+|[^\w\s]")
        marks = re.compile(f"[{WORD_MARKS}]")
        alphabet = ("abcXYZ_09éßÄ \t.,;:!?-+[]{}()“”«»…|/\\@#$%^&*~`'\"" "αβγ абв שלום عربي ไทย 한국어"
                    "東京日本語です。カタカナｶﾀｶﾅ々〆〇𠮷\u200b\u00a0①²½ⅫＡＢＣ１２３！？　ㄱㅏ")
        rng = random.Random(1300)
        for _ in range(600):
            chars = [rng.choice(alphabet) if rng.random() < 0.9 else chr(rng.randrange(0x110000))
                     for _ in range(rng.randrange(40))]
            line = "".join(c for c in chars if not marks.match(c) and not 0xD800 <= ord(c) <= 0xDFFF)
            with self.subTest(line=line):
                self.assertEqual(tokens(line), before.findall(line))

    def test_mark_table_matches_this_python(self) -> None:
        """The fixed mark table has every combining mark this Python knows, and nothing else it has assigned.

        On Python 3.10 (Unicode 13) this checks every Unicode 13 mark; on a Python newer than the
        table's Unicode version, new marks are reported by a skip that asks to regenerate the table.
        """
        import unicodedata

        from pilcrow.marks import COMBINING_MARKS, UNICODE_VERSION
        table = re.compile(f"[{COMBINING_MARKS}]")
        missing, wrong = [], []
        for code in range(sys.maxunicode + 1):
            char = chr(code)
            category = unicodedata.category(char)
            if category in ("Mn", "Mc", "Me"):
                if not table.match(char):
                    missing.append(f"U+{code:04X}")
            elif table.match(char) and category != "Cn":
                wrong.append(f"U+{code:04X} {category}")
        self.assertEqual(wrong, [])
        here, fixed = (tuple(map(int, v.split("."))) for v in (unicodedata.unidata_version, UNICODE_VERSION))
        if missing and here > fixed:
            self.skipTest(f"Unicode {unicodedata.unidata_version} adds {len(missing)} combining marks; "
                          "regenerate src/pilcrow/marks.py with scripts/make_mark_table.py")
        self.assertEqual(missing, [])

    def test_pairing_rules(self) -> None:
        from pilcrow.review import (
            MAX_WORD_TOKENS,
            MIN_WORD_SIMILARITY,
            pairable,
            paired,
        )
        self.assertEqual(MIN_WORD_SIMILARITY, 0.5)
        self.assertTrue(pairable("The cat sat.", "The dog sat."))  # 3 of 4 words: 0.75
        self.assertTrue(pairable("a b c d", "a b x y"))  # exactly 0.5
        self.assertFalse(pairable("a b c d", "a x y z"))  # 0.25
        words = " ".join(["w"] * MAX_WORD_TOKENS)
        self.assertTrue(pairable(words, words))
        self.assertFalse(pairable(words + " w", words + " v"))  # one line over the cap
        self.assertFalse(pairable(words + " w", words))
        for mark in ("[-", "-]", "{+", "+}"):
            self.assertFalse(pairable(f"The {mark} cat.", "The dog."), mark)
            self.assertFalse(pairable("The dog.", f"The {mark} cat."), mark)
        self.assertEqual(paired(["The cat sat.", "", "It was warm."], ["The dog sat.", "", "It was hot."]),
                         ["~ The [-cat-]{+dog+} sat.", " ", "~ It was [-warm-]{+hot+}."])
        self.assertIsNone(paired(["The cat sat."], ["The dog sat.", "More."]))
        self.assertIsNone(paired(["The cat sat.", "It was warm."], ["The dog sat.", "Rain fell all night."]))

    def test_whole_line_fallback_is_the_plain_diff(self) -> None:
        from pilcrow.review import prose_diff
        long = " ".join(f"w{n}" for n in range(201))
        for old, new in (("A.\nThe cat sat.\nB.", "A.\nThe cat sat.\nIt purred.\nB."),
                         ("A.\nThe cat sat.\nB.", "A.\nRain fell all night.\nB."),
                         (f"A.\n{long} x\nB.", f"A.\n{long} y\nB."),
                         ("A.\nWrite {+x+}.\nB.", "A.\nWrite {+y+}.\nB."),
                         ("A.\nGone.\nB.", "A.\nB.")):
            with self.subTest(old=old[:40], new=new[:40]):
                self.assertEqual(prose_diff(old, new, marks=True), prose_diff(old, new))
        self.assertEqual(prose_diff("same", "same", marks=True), [])

    def test_hunks_match_unified_diff(self) -> None:
        """With pairing switched off, the word diff is exactly difflib's unified diff, hunk headers included."""
        from unittest.mock import patch

        from pilcrow import review
        rng = random.Random(7)
        vocabulary = ["", "A.", "B.", "C.", "D.", "E.", "F."]
        with patch.object(review, "paired", return_value=None):
            for _ in range(200):
                old = "\n".join(rng.choice(vocabulary) for _ in range(rng.randrange(30)))
                new = "\n".join(rng.choice(vocabulary) for _ in range(rng.randrange(30)))
                with self.subTest(old=old, new=new):
                    self.assertEqual(review.prose_diff(old, new, marks=True), review.prose_diff(old, new))

    def test_lines_without_a_typed_number_align_as_before(self) -> None:
        """Issue #107: NumberedLines aligns lines without a typed paragraph number exactly as ProseLines does."""
        from pilcrow.review import NumberedLines, ProseLines
        rng = random.Random(107)
        vocabulary = ["", "A.", "B.", "C.", "We had 3.", "2020. Then.", "- Item.", "MD. Doctor.", "12.) Closed."]
        for _ in range(200):
            old = [rng.choice(vocabulary) for _ in range(rng.randrange(30))]
            new = [rng.choice(vocabulary) for _ in range(rng.randrange(30))]
            with self.subTest(old=old, new=new):
                self.assertEqual(NumberedLines(old, new).get_opcodes(), ProseLines(old, new).get_opcodes())

    def test_renumbered_lines_give_valid_hunks(self) -> None:
        """With typed numbers, every hunk still holds the old and new lines its header names, in order."""
        from unittest.mock import patch

        from pilcrow import review
        rng = random.Random(1071)
        vocabulary = ["", "A.", "B.", "1. A.", "2. A.", "3. B.", "IV. B.", "- 2.1. C.", "  - ii. C.", "# 3. Head"]
        with patch.object(review, "paired", return_value=None):
            for _ in range(200):
                old = [rng.choice(vocabulary) for _ in range(rng.randrange(30))]
                new = [rng.choice(vocabulary) for _ in range(rng.randrange(30))]
                if old == new:
                    continue
                diff = review.word_diff(old, new)
                with self.subTest(old=old, new=new):
                    self.assertEqual(diff[:2], ["--- OLD", "+++ NEW"])
                    seen_old, seen_new = [], []
                    for line in diff[2:]:
                        header = re.fullmatch(r"@@ -(\d+)(?:,(\d+))? \+(\d+)(?:,(\d+))? @@", line)
                        if header:
                            a, a_len, b, b_len = (int(g) if g is not None else None for g in header.groups())
                            a_start = a - 1 if a_len != 0 else a
                            b_start = b - 1 if b_len != 0 else b
                            hunk_old: list[str] = []
                            hunk_new: list[str] = []
                            seen_old.append((a_start, 1 if a_len is None else a_len, hunk_old))
                            seen_new.append((b_start, 1 if b_len is None else b_len, hunk_new))
                            continue
                        if line[0] in " -":
                            hunk_old.append(line[1:])
                        if line[0] in " +":
                            hunk_new.append(line[1:])
                    for lines, seen in ((old, seen_old), (new, seen_new)):
                        for start, length, hunk in seen:
                            self.assertEqual(hunk, lines[start:start + length])
                    # Hunks are in order and never overlap; the lines between them are unchanged.
                    for seen in (seen_old, seen_new):
                        self.assertEqual(seen, sorted(seen, key=lambda item: item[0]))

    def test_renumbered_lines_pair_with_their_own_text(self) -> None:
        from pilcrow.review import prose_diff
        old = "1. Scope.\n\n2. Term.\n\n3. Notices.\n\n- 4. Item.\n\n# V. Annex"
        new = "1. Scope.\n\n2. Payment.\n\n3. Term.\n\n4. Notices.\n\n- 5. Item.\n\n# VI. Annex"
        self.assertEqual(prose_diff(old, new, marks=True), [
            "--- OLD", "+++ NEW", "@@ -1,9 +1,11 @@", " 1. Scope.", "+", "+2. Payment.", " ",
            "~ [-2-]{+3+}. Term.", " ", "~ [-3-]{+4+}. Notices.", " ", "~ - [-4-]{+5+}. Item.", " ",
            "~ # [-V-]{+VI+}. Annex"])
        # A renumbered line right after a replaced block of another size still pairs on its own.
        self.assertEqual(prose_diff("A.\n2. X.\nB.", "Q.\nR.\n3. X.\nB.", marks=True)[3:],
                         ["-A.", "+Q.", "+R.", "~ [-2-]{+3+}. X.", " B."])
        # The plain diff is difflib's, unchanged by #107.
        self.assertEqual(prose_diff(old, new)[3:8], [" 1. Scope.", " ", "-2. Term.", "+2. Payment.", " "])

    def test_renumbered_flat_table_rows_pair_with_their_own_text(self) -> None:
        from pilcrow.review import number_key, prose_diff
        old = "\n".join([
            "[Table]", "", "| 1. Scope. |", "| 2. Term. |", "| 3. Notices. |",
            "| [span=2] 4. A \\| 9. B | Owner |", "| [vertical-merge=restart] # V. Annex |", "", "[/Table]",
        ])
        new = "\n".join([
            "[Table]", "", "| 1. Intro. |", "| 2. Scope. |", "| 3. Term. |", "| 4. Notices. |",
            "| [span=2] 5. A \\| 9. B | Owner |", "| [vertical-merge=restart] # VI. Annex |", "", "[/Table]",
        ])
        self.assertEqual(prose_diff(old, new, marks=True)[3:], [
            " [Table]", " ", "+| 1. Intro. |",
            "~ | [-1-]{+2+}. Scope. |", "~ | [-2-]{+3+}. Term. |", "~ | [-3-]{+4+}. Notices. |",
            "~ | [span=2] [-4-]{+5+}. A \\| 9. B | Owner |",
            "~ | [vertical-merge=restart] # [-V-]{+VI+}. Annex |", " ", " [/Table]",
        ])
        # Escaped delimiters, escaped backslashes, and merge prefixes stay distinct.
        self.assertEqual(number_key("| 1. A \\| 2. B |"), "| \0A \\| 2. B |")
        self.assertEqual(number_key("| 1. A \\\\ | 2. B |"), "| \0A \\\\ | \0B |")
        self.assertEqual(number_key("| [span=2] 1. Scope. |"), "| [span=2] \0Scope. |")
        self.assertEqual(number_key("| \\[span=2] 1. Scope. |"), "| \\[span=2] 1. Scope. |")
        self.assertNotEqual(number_key("| [span=2] 1. Scope. |"), number_key("| 1. Scope. |"))


class InvisibleChangeTests(unittest.TestCase):
    """Issue #137: changed prose lines that differ only by invisible characters or normalization."""

    def test_the_table_is_fixed_and_leaves_out_the_joiners(self) -> None:
        from pilcrow.review import INVISIBLE
        self.assertEqual(sorted(INVISIBLE), [
            "\u00ad", "\u061c", "\u200b", "\u200e", "\u200f", "\u202a", "\u202b", "\u202c", "\u202d", "\u202e",
            "\u2060", "\u2066", "\u2067", "\u2068", "\u2069", "\ufeff"])
        self.assertNotIn("\u200c", INVISIBLE)
        self.assertNotIn("\u200d", INVISIBLE)
        self.assertEqual(INVISIBLE["\u200b"], "zero-width space")
        self.assertEqual(INVISIBLE["\ufeff"], "byte order mark")
        self.assertEqual(INVISIBLE["\u00ad"], "soft hyphen")

    def test_invisible_change_wording(self) -> None:
        from pilcrow.review import invisible_change
        nfc = "The café opened."
        nfd = nfc.replace("é", "e\u0301")
        cases = {
            ("coffee", "cof\u200bfee"): "zero-width space (U+200B) added",
            ("cof\u200bfee", "coffee"): "zero-width space (U+200B) removed",
            ("cof\u200bfee", "cof\u00adfee"): "soft hyphen (U+00AD) added, zero-width space (U+200B) removed",
            ("cof\u00adfee", "cof\u200bfee"): "zero-width space (U+200B) added, soft hyphen (U+00AD) removed",
            # A zero-width space that moved is removed in one place and added in another.
            ("cof\u200bfee", "coff\u200bee"): "zero-width space (U+200B) added, zero-width space (U+200B) removed",
            ("a\u200e\u200fb", "a\u200f\u200eb"): ("left-to-right mark (U+200E) added, right-to-left mark (U+200F) added, "
                                                  "left-to-right mark (U+200E) removed, right-to-left mark (U+200F) removed"),
            ("a\u200b\u200bb", "a\u200bb"): "zero-width space (U+200B) removed",
            # Added kinds first, then removed ones, each in table (code point) order.
            ("abc", "\u202eabc\u202c"): ("pop directional formatting (U+202C) added, "
                                         "right-to-left override (U+202E) added"),
            ("x", "\u2066x\u2069\u2060\u061c"): ("Arabic letter mark (U+061C) added, word joiner (U+2060) added, "
                                                 "left-to-right isolate (U+2066) added, pop directional isolate (U+2069) added"),
            (nfc, nfd): "Unicode normalization changed (the text is the same once composed)",
            (nfd, nfc): "Unicode normalization changed (the text is the same once composed)",
            (nfc, "\ufeff" + nfd): ("byte order mark (U+FEFF) added, "
                                    "Unicode normalization changed (the text is the same once composed)"),
            # Hangul syllables and their conjoining jamo.
            ("한국", "\u1112\u1161\u11ab\u1100\u116e\u11a8"): "Unicode normalization changed (the text is the same once composed)",
        }
        for (old, new), expected in cases.items():
            with self.subTest(old=old, new=new):
                self.assertEqual(invisible_change(old, new), expected)
        for old, new in [
            ("same", "same"),
            ("coffee", "toffee"),
            ("coffee", "cof\u200bfee."),
            # Joiners are never invisible changes.
            ("می\u200cخواهم", "میخواهم"), ("👩\u200d💻", "👩💻"), ("a\u200cb", "a\u200db"),
            # Lookalikes are visible changes for this purpose.
            ("non-breaking", "non\u2011breaking"), ("a", "\u0430"), ("A", "\uff21"),
            # NFC comes first: a zero-width space between a letter and its accent keeps them apart.
            ("é", "e\u200b\u0301"),
            # Only NFC: compatibility forms (NFKC) are visible changes.
            ("fi", "\ufb01"), ("2", "\u00b2"),
        ]:
            with self.subTest(old=old, new=new):
                self.assertIsNone(invisible_change(old, new))

    def test_visible_marks_only_inside_word_marks(self) -> None:
        from pilcrow.review import paired, visible, word_marks
        self.assertEqual(visible("a\u200bb\ufeff\u200c\u200d"), "a⟨U+200B⟩b⟨U+FEFF⟩\u200c\u200d")
        self.assertEqual(word_marks("It serves coffee.", "It serves cof\u200bfee."),
                         "It serves [-coffee-]{+cof⟨U+200B⟩fee+}.")
        self.assertEqual(word_marks("\u200bOld one.", "\u200bNew one."), "\u200b[-Old-]{+New+} one.")
        self.assertEqual(word_marks("x\u202e y", "x y"), "x[-⟨U+202E⟩-] y")
        self.assertEqual(paired(["\ufeffThe café."], ["The café."]), ["~ [-⟨U+FEFF⟩-]The café."])

    def test_round_trip_with_invisible_characters(self) -> None:
        """word_marks still round-trips, once each ⟨U+XXXX⟩ inside a mark is read as its character."""
        from pilcrow.review import INVISIBLE, word_marks
        pieces = [*INVISIBLE, "\u200c", "\u200d", "\u0301", "e", "é", "cat", "東", "42", " ", ".", "-", "+", "(", "👩"]
        rng = random.Random(137)
        for _ in range(600):
            old = "".join(rng.choice(pieces) for _ in range(rng.randrange(14)))
            new = list(old)
            for _ in range(rng.randrange(4)):
                at = rng.randrange(len(new) + 1)
                new[at:at + rng.randrange(3)] = rng.choice(pieces)
            new_line = "".join(new)
            with self.subTest(old=old, new=new_line):
                marked = word_marks(old, new_line)
                self.assertEqual(unmark(marked, "old"), old, marked)
                self.assertEqual(unmark(marked, "new"), new_line, marked)
                self.assertFalse(set(re.sub(r"\[-.*?-\]|\{\+.*?\+\}", "", marked, flags=re.S)) - set(old + new_line))

    def test_reports_without_invisible_differences_are_unchanged(self) -> None:
        """With no table character and no normalization-only pair, marks and the section are as before #137."""
        import unicodedata
        from unittest import mock

        from pilcrow import review
        pieces = ["the", "cat", "Größe", "é", "e", "\u0301", "\u0308", "\u200c", "\u200d", "\u2011", "\u0430",
                  "東京", "본", "می", "हिन्दी", "42", " ", "  ", ",", ".", "-", "+", "[", "{", "👩", "|"]
        rng = random.Random(1370)
        checked = 0
        for _ in range(600):
            old = ["".join(rng.choice(pieces) for _ in range(rng.randrange(8))) for _ in range(rng.randrange(1, 6))]
            new = list(old)
            for _ in range(rng.randrange(1, 4)):
                at = rng.randrange(len(new) + 1)
                new[at:at + rng.randrange(2)] = ["".join(rng.choice(pieces) for _ in range(rng.randrange(8)))]
            if any(x != y and unicodedata.normalize("NFC", x) == unicodedata.normalize("NFC", y)
                   for x in old for y in new):
                continue
            checked += 1
            a, b = "\n".join(old), "\n".join(new)
            with self.subTest(old=old, new=new):
                for marks in (False, True):
                    self.assertEqual(review.invisible_lines(a, b, marks), [])
                    diff = review.prose_diff(a, b, marks)
                    with mock.patch.object(review, "visible", lambda text: text):
                        self.assertEqual(review.prose_diff(a, b, marks), diff)
        self.assertGreater(checked, 400)

    def test_the_section_is_capped(self) -> None:
        from unittest import mock

        from pilcrow import review
        old = "\n".join(f"Line {n}." for n in range(5))
        new = "\n".join(f"Line\u200b {n}." for n in range(5))
        self.assertEqual(len(review.invisible_lines(old, new)), 5)
        with mock.patch.object(review, "MAX_DIFF_LINES", 3):
            self.assertEqual(review.invisible_lines(old, new), [
                "~ line 1: zero-width space (U+200B) added", "~ line 2: zero-width space (U+200B) added",
                "~ line 3: zero-width space (U+200B) added", "… 2 more invisible changes omitted"])

    def test_unequal_blocks_pair_on_a_unique_reading(self) -> None:
        """Issue #151: in a replaced block whose line count changed, a line pairs with the one
        line on each side that reads the same, and only when that reading is unique."""
        from pilcrow.review import invisible_lines
        # Two lines replaced by three: "Alpha." reads the same once on each side.
        self.assertEqual(invisible_lines("Alpha.\nBravo.", "Alpha\u200b.\nCharlie.\nDelta."),
                         ["~ line 1: zero-width space (U+200B) added"])
        self.assertEqual(invisible_lines("Alpha\u200b.\nCharlie.\nDelta.", "Alpha.\nBravo."),
                         ["~ line 1: zero-width space (U+200B) removed"])
        # A line added next to an invisible edit leaves the edit a 1:1 replacement, which pairs.
        self.assertEqual(invisible_lines("Alpha.\nBravo.", "Alpha\u200b.\nBravo.\nCharlie."),
                         ["~ line 1: zero-width space (U+200B) added"])
        # Pairs are found in any order and listed in new-line order.
        self.assertEqual(invisible_lines("Bravo.\nAlpha.\nX.", "Alpha\u200b.\nY.\nZ.\nBravo\u00ad."), [
            "~ line 1: zero-width space (U+200B) added", "~ line 4: soft hyphen (U+00AD) added"])
        # Normalization pairs the same way.
        self.assertEqual(invisible_lines("Café.\nX.", "Cafe\u0301.\nY.\nZ."),
                         ["~ line 1: Unicode normalization changed (the text is the same once composed)"])
        # Renumbered clauses pair under --word-diff only, where they are visible edits anyway.
        old, new = "1. Scope.\n2. Te\u200brm.", "1. Scope.\n3. Term."
        self.assertEqual(invisible_lines(old, new, True), [])
        self.assertEqual(invisible_lines(old, new, False), [])

    def test_unequal_blocks_never_guess(self) -> None:
        from pilcrow.review import invisible_lines
        for name, (old, new) in {
            # The reading occurs twice among the new lines, or twice among the old ones.
            "two identical new lines": ("Same.\nX.", "Same\u200b.\nSame.\nY.\nZ."),
            "two identical old lines": ("Same.\nSame.\nX.", "Same\u200b.\nY."),
            "two identical lines on each side": ("Same.\nSame.\nX.", "Same\u200b.\nSame.\nY.\nZ."),
            # A line that reads as nothing at all is never matched.
            "blank reading": ("\u200b\nX.", "\nY.\nZ."),
            # A visible edit, and the joiners, which are not invisible changes.
            "visible edit": ("It serves coffee.\nX.", "It serves cof\u200bfee daily.\nY.\nZ."),
            "ZWNJ": ("من می\u200cخواهم بروم.\nX.", "من میخواهم بروم.\nY.\nZ."),
            "ZWJ": ("Team 👩\u200d💻 here.\nX.", "Team 👩💻 here.\nY.\nZ."),
        }.items():
            with self.subTest(name):
                for marks in (False, True):
                    self.assertEqual(invisible_lines(old, new, marks), [])

    def test_moved_blocks_are_searched_too(self) -> None:
        from pilcrow.review import alignment, invisible_lines, moved_lines, moves
        rest = [f"Line {k} stays where it is." for k in range(10)]
        block = [f"Moved line {k} of the block." for k in range(4)]
        for name, (moved, entry) in {
            "same line count": ([block[0], "Moved line 1 of\u200b the block.", *block[2:]], 12),
            # A line added inside the block next to the edited one: an unequal run in the block.
            "line added beside it": ([block[0], "Moved line 1 of\u200b the block.", "Inserted.", *block[2:]], 12),
        }.items():
            with self.subTest(name):
                old, new = [*block, *rest], [*rest, *moved]
                found = moves(old, new, alignment(old, new).get_opcodes())
                self.assertEqual(len(found), 1)
                for marks in (False, True):
                    self.assertEqual(invisible_lines("\n".join(old), "\n".join(new), marks),
                                     [f"~ line {entry}: zero-width space (U+200B) added"])
                # The prose diff shows the block as removed and added lines, so only the moved
                # block pairs them.
                self.assertEqual(invisible_lines("\n".join(old), "\n".join(new), found=[]), [])
                self.assertEqual(moved_lines(old, new, alignment(old, new))[1], 1)

    def test_a_line_found_twice_is_listed_once_in_new_line_order(self) -> None:
        from pilcrow.review import invisible_lines
        # The same block as a replaced block and as a "moved" one: one entry, not two.
        self.assertEqual(invisible_lines("Alpha.\nBravo.", "Alpha\u200b.\nCharlie.\nDelta.", found=[(0, 2, 0, 3)]),
                         ["~ line 1: zero-width space (U+200B) added"])
        # Entries of moved blocks sort with the others by new line, whatever order blocks come in.
        self.assertEqual(invisible_lines("Alpha.\nKept.\nBravo.", "Bravo\u200b.\nKept.\nAlpha\u00ad.",
                                         found=[(0, 1, 2, 3), (2, 3, 0, 1)]),
                         ["~ line 1: zero-width space (U+200B) added", "~ line 3: soft hyphen (U+00AD) added"])


class ProseAlignmentTests(unittest.TestCase):
    """Issue #115: the prose diff aligns on lines unique to both sides (patience diff)."""

    @staticmethod
    def changed(diff: list[str]) -> list[str]:
        return [line for line in diff[2:] if line.startswith(("-", "+", "~"))]

    def test_scattered_edits_among_blank_and_repeated_lines(self) -> None:
        from pilcrow.review import prose_diff

        def prose(edited: set[int]) -> str:
            lines = []
            for k in range(40):
                text = f"Clause {k} binds the parties."
                lines += [f"Chapter {k}", text.replace("binds", "bound") if k in edited else text, "Yes.", text, "Yes.", text]
            return "\n\n".join(lines) + "\n"

        edited = {3, 11, 19, 27, 35}
        old, new = prose(set()), prose(edited)
        lines = old.splitlines()
        # Over difflib's 200-line autojunk threshold, with blank and repeated lines over 1% each.
        self.assertGreater(len(lines), 200)
        self.assertGreater(lines.count("") / len(lines), 0.01)
        self.assertGreater(lines.count("Yes.") / len(lines), 0.01)
        diff = prose_diff(old, new)
        self.assertEqual(self.changed(diff), [line for k in sorted(edited) for line in
                                              (f"-Clause {k} binds the parties.", f"+Clause {k} bound the parties.")])
        self.assertEqual(self.changed(prose_diff(old, new, marks=True)),
                         [f"~ Clause {k} [-binds-]{{+bound+}} the parties." for k in sorted(edited)])

    def test_adjacent_edits_in_a_block_form_table_stay_separate(self) -> None:
        from pilcrow.review import prose_diff

        def table(edited: int | None) -> str:
            blocks = ["[Table]"]
            for k in range(20):
                answer, note = ("Yes." if k % 3 else "No."), f"See note {k}."
                if k == edited:
                    answer, note = "No.", f"See note {k} and annex B."
                blocks += ["[Row]", "[Cell]", f"Requirement {k}: the system logs every change.",
                           "[Cell]", answer, "[Cell]", note, "[/Row]"]
            return "\n\n".join([*blocks, "[/Table]"]) + "\n"

        old, new = table(None), table(7)
        self.assertGreater(len(old.splitlines()), 200)
        self.assertEqual(prose_diff(old, new)[2:], [
            "@@ -120,11 +120,11 @@", " ", " [Cell]", " ", "-Yes.", "+No.", " ", " [Cell]", " ",
            "-See note 7.", "+See note 7 and annex B.", " ", " [/Row]", " "])

    def test_anchorless_worst_cases_stay_fast(self) -> None:
        from pilcrow.review import ProseLines, prose_diff
        same = ["Same."] * 5000
        inserted = same[:1000] + ["New 1."] + same[1000:2500] + ["New 2."] + same[2500:4000] + ["New 3."] + same[4000:]
        started = time.perf_counter()
        diff = prose_diff("\n".join(same), "\n".join(inserted))
        self.assertEqual(self.changed(diff), ["+New 1.", "+New 2.", "+New 3."])
        self.assertEqual(self.changed(prose_diff("\n".join(inserted), "\n".join(same), marks=True)),
                         ["-New 1.", "-New 2.", "-New 3."])
        # No line occurs once on either side, so nothing anchors the alignment.
        rng = random.Random(115)
        cases = [
            (["", "Para."] * 2500, ["Para.", "", ""] * 1700),
            ([f"L{k % 100}" for k in range(10000)], [f"L{k * 7 % 100}" for k in range(10000)]),
            ([f"L{rng.randrange(30)}" for _ in range(5000)], [f"L{rng.randrange(30)}" for _ in range(5000)]),
            (["x", "y"] * 5000, ["y", "x"] * 5000),
        ]
        for old, new in cases:
            matcher = ProseLines(old, new)
            rebuilt = []
            for tag, i1, i2, j1, j2 in matcher.get_opcodes():
                rebuilt += old[i1:i2] if tag == "equal" else new[j1:j2]
            self.assertEqual(rebuilt, new)
            prose_diff("\n".join(old), "\n".join(new), marks=True)
        self.assertLess(time.perf_counter() - started, 5)

    def test_sparse_edits_in_a_large_repeated_table_do_not_collapse(self) -> None:
        from pilcrow.review import prose_diff, shortest_edit
        old = [f"| Answer {k % 5} |" for k in range(45_000)]
        new = list(old)
        edited = [k * 2000 + 10 for k in range(20)]
        for index in edited:
            new[index] = "| Changed |"
        diff = prose_diff("\n".join(old), "\n".join(new))
        self.assertFalse(diff[-1].startswith("…"), diff[-1])
        self.assertEqual(
            self.changed(diff),
            [line for index in edited for line in (f"-{old[index]}", "+| Changed |")],
        )
        # Retaining the 1,000-edit cap aligns a 1,300-row table with 300 replacements (600 edits).
        old_ends = [f"| Answer {k % 5} |" for k in range(1300)]
        new_ends = list(old_ends)
        for k in range(150):
            new_ends[k] = f"| Top {k % 5} |"
            new_ends[1150 + k] = f"| Bot {k % 5} |"
        end_diff = prose_diff("\n".join(old_ends), "\n".join(new_ends))
        self.assertFalse(end_diff[-1].startswith("…"), end_diff[-1])
        self.assertEqual(sum(line.startswith("-") for line in end_diff[2:]), 300)
        self.assertEqual(sum(line.startswith("+") for line in end_diff[2:]), 300)
        self.assertIsNone(shortest_edit(["a"] * 100, ["b"] * 100, 200, max_steps=10))

    def test_plain_diff_keeps_the_unified_diff_format(self) -> None:
        """Without repeated lines both alignments agree, so the output is difflib.unified_diff's."""
        import difflib

        from pilcrow.review import prose_diff
        rng = random.Random(1150)
        fresh = (f"Line {n}." for n in range(10**6))
        for _ in range(200):
            old = [next(fresh) for _ in range(rng.randrange(25))]
            new = []
            for line in old:
                roll = rng.random()
                if roll < 0.15:
                    continue  # deleted
                if roll < 0.3:
                    new.append(next(fresh))  # replaced
                    continue
                new.append(line)
                if roll > 0.85:
                    new += [next(fresh) for _ in range(rng.randrange(1, 3))]  # inserted after
            if rng.random() < 0.2:
                new.insert(0, next(fresh))
            if old == new:
                continue
            with self.subTest(old=old, new=new):
                expected = list(difflib.unified_diff(old, new, "OLD", "NEW", n=3, lineterm=""))
                self.assertEqual(prose_diff("\n".join(old), "\n".join(new)), expected)
        # Empty sides use difflib's "start,0" hunk ranges.
        self.assertEqual(prose_diff("", "A.\nB."), ["--- OLD", "+++ NEW", "@@ -0,0 +1,2 @@", "+A.", "+B."])
        self.assertEqual(prose_diff("A.", ""), ["--- OLD", "+++ NEW", "@@ -1 +0,0 @@", "-A."])

    def test_alignment_is_valid_on_repeated_lines(self) -> None:
        """Every alignment turns the old lines into the new ones and matches no unequal lines."""
        from pilcrow.review import NumberedLines, ProseLines
        rng = random.Random(1151)
        vocabulary = ["", "", "A.", "B.", "Yes.", "[Cell]", "1. A.", "2. A.", "Unique."]
        for _ in range(400):
            old = [rng.choice(vocabulary) for _ in range(rng.randrange(40))]
            new = [rng.choice(vocabulary) for _ in range(rng.randrange(40))]
            for matcher in (ProseLines(old, new), NumberedLines(old, new)):
                with self.subTest(old=old, new=new, matcher=type(matcher).__name__):
                    blocks = matcher.get_matching_blocks()
                    self.assertEqual(blocks[-1], (len(old), len(new), 0))
                    end_a = end_b = 0
                    for i, j, size in blocks[:-1]:
                        self.assertGreater(size, 0)
                        self.assertGreaterEqual(i, end_a)
                        self.assertGreaterEqual(j, end_b)
                        self.assertFalse(i == end_a and j == end_b and (i, j) != (0, 0), "touching blocks are joined")
                        end_a, end_b = i + size, j + size
                    rebuilt = []
                    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
                        rebuilt += old[i1:i2] if tag == "equal" else new[j1:j2]
                    self.assertEqual(rebuilt, new)

    def test_shortest_edit_finds_a_longest_common_subsequence(self) -> None:
        from pilcrow.review import shortest_edit
        rng = random.Random(1152)
        for _ in range(400):
            old = [rng.choice("abc") for _ in range(rng.randrange(12))]
            new = [rng.choice("abc") for _ in range(rng.randrange(12))]
            # Longest common subsequence length, by dynamic programming.
            longest = [[0] * (len(new) + 1) for _ in range(len(old) + 1)]
            for i in range(len(old) - 1, -1, -1):
                for j in range(len(new) - 1, -1, -1):
                    longest[i][j] = (longest[i + 1][j + 1] + 1 if old[i] == new[j]
                                     else max(longest[i + 1][j], longest[i][j + 1]))
            edits = len(old) + len(new) - 2 * longest[0][0]
            with self.subTest(old=old, new=new):
                blocks = shortest_edit(old, new, edits)
                assert blocks is not None
                for i, j, size in blocks:
                    self.assertEqual(old[i:i + size], new[j:j + size])
                self.assertEqual(sum(size for _, _, size in blocks), longest[0][0])
                if edits:
                    self.assertIsNone(shortest_edit(old, new, edits - 1))


class MovedProseTests(unittest.TestCase):
    """Issue #145: blocks of prose the diff shows as removed in one place and added in another."""

    REST = [f"Line {k} stays where it is." for k in range(10)]

    @staticmethod
    def moved(old: list[str], new: list[str], marks: bool = False) -> tuple[list[str], int]:
        from pilcrow.review import alignment, moved_lines
        return moved_lines(old, new, alignment(old, new, marks), marks)

    def test_a_block_needs_two_unique_anchors_making_up_half_of_it(self) -> None:
        block = ["First kept line.", "Old second line.", "Old third line.", "Last kept line."]
        edited = ["First kept line.", "New second line.", "New third line.", "Last kept line."]
        self.assertEqual(self.moved([*block, *self.REST], [*self.REST, *edited]), (
            ["~ old lines 1–4 → new lines 11–14, 2 lines changed:", "  - Old second line.", "  - Old third line.",
             "  + New second line.", "  + New third line."], 1))
        self.assertEqual(self.moved([*block, *self.REST], [*self.REST, *edited], marks=True), (
            ["~ old lines 1–4 → new lines 11–14, 2 lines changed:", "  ~ [-Old-]{+New+} second line.",
             "  ~ [-Old-]{+New+} third line."], 1))
        # Blank lines do not count, so a paragraph break in the block changes nothing.
        spaced = [block[0], "", *block[1:]]
        self.assertEqual(self.moved([*spaced, *self.REST], [*self.REST, *spaced])[0],
                         ['~ old lines 1–5 → new lines 11–15, unchanged: "First kept line." … "Last kept line."'])
        # Fewer anchors than half of the block's non-blank lines on one side: not reported.
        longer = [*edited[:3], "New fourth line.", edited[3]]
        self.assertEqual(self.moved([*block, *self.REST], [*self.REST, *longer]), ([], 0))
        self.assertEqual(self.moved([*longer, *self.REST], [*self.REST, *block]), ([], 0))

    def test_single_lines_repeated_text_and_block_markers_are_not_moves(self) -> None:
        self.assertEqual(self.moved(["Moved alone.", *self.REST], [*self.REST, "Moved alone."]), ([], 0))
        # Lines that occur elsewhere on either side could be another copy.
        twice = ["Signed.", "Dated."]
        self.assertEqual(self.moved([*twice, *self.REST, *twice], [*self.REST, *twice, *twice]), ([], 0))
        self.assertEqual(self.moved([*twice, *self.REST], [*self.REST, *twice, "Signed."]), ([], 0))
        # A block marker or empty placeholder is not text: one line of text between them is a one-line move.
        for opening, closing in (("[Text box]", "[/Text box]"), ("[Table]", "[/Table]"),
                                 ("[Cell span=2]", "(empty)"), ("[Footnote]", "[/Footnote]")):
            with self.subTest(opening):
                boxed = [opening, "", "Only line of the box.", "", closing]
                self.assertEqual(self.moved([*boxed, *self.REST], [*self.REST, *boxed]), ([], 0))
        boxed = ["[Text box]", "", "First line.", "Second line.", "", "[/Text box]"]
        self.assertEqual(self.moved([*boxed, *self.REST], [*self.REST, *boxed])[0],
                         ['~ old lines 3–4 → new lines 13–14, unchanged: "First line." … "Second line."'])

    def test_an_edited_first_or_last_line_belongs_to_the_block(self) -> None:
        block = ["# Methods", "", "Methods one.", "Methods two.", "Methods three."]
        renamed = ["# Method", *block[1:]]
        self.assertEqual(self.moved([*block, *self.REST], [*self.REST, *renamed]), (
            ["~ old lines 1–5 → new lines 11–15, 1 line changed:", "  - # Methods", "  + # Method"], 1))
        self.assertEqual(self.moved([*block, *self.REST], [*self.REST, *renamed], marks=True)[0],
                         ["~ old lines 1–5 → new lines 11–15, 1 line changed:", "  ~ # [-Methods-]{+Method+}"])
        ending = [*block[:4], "Methods three, edited."]
        self.assertEqual(self.moved([*block, *self.REST], [*self.REST, *ending])[0], [
            "~ old lines 1–5 → new lines 11–15, 1 line changed:", "  - Methods three.", "  + Methods three, edited."])
        # Unrelated changed lines next to the block, or a blank pair alone, stay outside it.
        old = ["Removed for good.", "", *block[2:], "", "Gone too.", *self.REST]
        new = [*self.REST, "Something else entirely here.", "", *block[2:], "", "Brand new words."]
        self.assertEqual(self.moved(old, new)[0],
                         ['~ old lines 3–5 → new lines 13–15, unchanged: "Methods one." … "Methods three."'])

    def test_the_cap_cuts_inside_a_changed_block(self) -> None:
        from unittest.mock import patch

        from pilcrow import review
        block = ["Kept first.", *(f"Changed line {k} old." for k in range(2)), "Kept last."]
        edited = ["Kept first.", *(f"Changed line {k} new." for k in range(2)), "Kept last."]
        for marks in (False, True):
            with self.subTest(marks=marks), patch.object(review, "MAX_DIFF_LINES", 2):
                lines, count = self.moved([*block, *self.REST], [*self.REST, *edited], marks)
                self.assertEqual(count, 1)
                self.assertEqual(lines[0], "~ old lines 1–4 → new lines 11–14, 2 lines changed:")
                self.assertEqual(lines[1], "  ~ Changed line 0 [-old-]{+new+}." if marks else "  - Changed line 0 old.")
                self.assertEqual(lines[2:], [f"… {1 if marks else 3} more moved prose lines omitted"])

    def test_several_blocks_are_listed_in_old_order(self) -> None:
        a, b = ["A one.", "A two."], ["B one.", "B two."]
        old = [*a, *self.REST[:5], *b, *self.REST[5:]]
        new = [*self.REST[:2], *b, *self.REST[2:8], *a, *self.REST[8:]]
        self.assertEqual(self.moved(old, new), ([
            '~ old lines 1–2 → new lines 11–12, unchanged: "A one." … "A two."',
            '~ old lines 8–9 → new lines 3–4, unchanged: "B one." … "B two."'], 2))

    def test_the_section_is_cut_at_the_cap(self) -> None:
        from unittest.mock import patch

        from pilcrow import review
        blocks = [[f"Block {k} first.", f"Block {k} second."] for k in range(4)]
        # Each block sits before a line that stays, so none of them joins the next.
        old = [*(line for k, block in enumerate(blocks) for line in (*block, self.REST[k])), *self.REST[4:]]
        new = [*self.REST, *(line for block in blocks for line in block)]
        lines, count = self.moved(old, new)
        self.assertEqual(count, 4)
        self.assertEqual(len(lines), 4)
        with patch.object(review, "MAX_DIFF_LINES", 3):
            lines, count = self.moved(old, new)
        self.assertEqual(count, 4)
        self.assertEqual(lines[3:], ["… 1 more moved prose lines omitted"])
        self.assertEqual(len(lines), 4)

    def test_markdown_escapes_the_block_and_fences_its_changes(self) -> None:
        from pilcrow.review import MOVED, Report, Section, markdown, text
        old = ["# *Bold* <b>start</b>.", "Use ``` here.", "End of [it](x)."]
        new = ["# *Bold* <b>start</b>.", "Use ``` there.", "End of [it](x)."]
        lines, count = self.moved([*old, *self.REST], [*self.REST, *new])
        report = Report(["--- OLD", "+++ NEW"], [Section(MOVED, lines, nested=True, count=count)], [], True)
        self.assertIn("\n\nMoved prose:\n~ old lines 1–3 → new lines 11–13, 1 line changed:\n"
                      "  - Use ``` here.\n  + Use ``` there.\n\n", text(report))
        self.assertIn("\n\n### Moved prose\n\n- `~` old lines 1–3 → new lines 11–13, 1 line changed\\:\n"
                      "  ````diff\n  - Use ``` here.\n  + Use ``` there.\n  ````\n\n", markdown(report, "a", "b"))
        lines, count = self.moved([*new, *self.REST], [*self.REST, *new])
        report = Report(["--- OLD", "+++ NEW"], [Section(MOVED, lines, nested=True, count=count)], [], True)
        self.assertIn('\n\n- `~` old lines 1–3 → new lines 11–13, unchanged\\: "\\# \\*Bold\\* &lt;b&gt;start&lt;/b&gt;." … '
                      '"End of \\[it\\](x)."\n\n', markdown(report, "a", "b"))

    def test_a_reversed_long_document_is_fast(self) -> None:
        from pilcrow.review import alignment, moved_lines
        pages = [[f"Page {p} line {k} says something." for k in range(10)] + [""] for p in range(2000)]
        old = [line for page in pages for line in page]
        new = [line for page in reversed(pages) for line in page]
        started = time.perf_counter()
        lines, count = moved_lines(old, new, alignment(old, new), False)
        self.assertLess(time.perf_counter() - started, 10)
        self.assertEqual(count, 1999)  # every page but the one the alignment keeps in place
