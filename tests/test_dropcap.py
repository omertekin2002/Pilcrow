"""Drop caps in prose: a drop cap frame joins the rest of its paragraph (issue #117).

Word draws a drop cap by moving the dropped letter (or word) into a paragraph of its own
whose w:pPr/w:framePr has w:dropCap "drop" or "margin"; the text still reads as one paragraph.

Run with ``python -m unittest discover -s tests -v`` from the project root.
"""

from __future__ import annotations

import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from typing import Any

try:
    from .test_cli import (
        COMMENTS_REL,
        NUMBERING_REL,
        PROJECT,
        R,
        W,
        abstract_num,
        anchored,
        comments_part,
        end,
        extract_outputs,
        level,
        list_item,
        make_docx,
        mark,
        marked,
        modern_text_box,
        num,
        numbering,
        paragraph,
        run,
        start,
    )
except ImportError:  # discovered with -s tests: the directory itself is on sys.path
    from test_cli import (  # type: ignore[no-redef]
        COMMENTS_REL,
        NUMBERING_REL,
        PROJECT,
        R,
        W,
        abstract_num,
        anchored,
        comments_part,
        end,
        extract_outputs,
        level,
        list_item,
        make_docx,
        mark,
        marked,
        modern_text_box,
        num,
        numbering,
        paragraph,
        run,
        start,
    )

STORY = "nce upon a time there was a fox. It ran."
JOINED = "Once upon a time there was a fox.\nIt ran.\n"


def frame(value: str | None = "drop") -> str:
    """A frame as Word writes it for a drop cap; ``None`` leaves out w:dropCap (an ordinary frame)."""
    cap = "" if value is None else f' w:dropCap="{value}"'
    return f'<w:framePr{cap} w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>'


def drop_cap(letter: str = "O", value: str | None = "drop", *, properties: str = "", content: str | None = None) -> str:
    """A drop cap paragraph: its frame, then the dropped letter in a large, lowered run."""
    body = content if content is not None else (
        f'<w:r><w:rPr><w:position w:val="-7"/><w:sz w:val="120"/></w:rPr><w:t>{letter}</w:t></w:r>')
    return (f'<w:p><w:pPr>{frame(value)}<w:spacing w:after="0" w:line="1186" w:lineRule="exact"/>'
            f'<w:textAlignment w:val="baseline"/>{properties}</w:pPr>{body}</w:p>')


class DropCapTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-dropcap-")
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.path = self.root / "story.docx"

    def extract(self, body: str, *, extra: dict[str, str] | None = None,
                relationships: str = "") -> tuple[str, dict[str, Any]]:
        from pilcrow.extract import extract

        make_docx(self.path, body, extra=extra, relationships=relationships)
        result = extract(self.path)
        return result.prose, result.metadata

    def test_the_reproduction_reads_as_one_paragraph(self) -> None:
        prose, meta = self.extract(drop_cap() + paragraph(STORY))
        self.assertEqual(prose, JOINED)
        # Exactly the companions of the same paragraph without a drop cap: no new warning.
        make_docx(self.root / "plain.docx", paragraph("O" + STORY))
        make_docx(self.root / "capped.docx", drop_cap() + paragraph(STORY))
        self.assertEqual(extract_outputs(self.root / "capped.docx"), extract_outputs(self.root / "plain.docx"))

    def test_a_margin_drop_cap_joins(self) -> None:
        self.assertEqual(self.extract(drop_cap(value="margin") + paragraph(STORY))[0], JOINED)

    def test_a_dropped_word_and_following_paragraphs(self) -> None:
        body = drop_cap("Once ") + paragraph("upon a time.") + paragraph("Next paragraph.")
        self.assertEqual(self.extract(body)[0], "Once upon a time.\n\nNext paragraph.\n")

    def test_no_drop_cap_and_ordinary_frames_stay_separate(self) -> None:
        for value in ("none", None):
            with self.subTest(value=value):
                prose, _ = self.extract(drop_cap(value=value) + paragraph(STORY))
                self.assertEqual(prose, "O\n\nnce upon a time there was a fox.\nIt ran.\n")

    def test_a_drop_cap_takes_the_heading_or_list_rendering_of_its_paragraph(self) -> None:
        heading = paragraph("hapter one", '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>')
        self.assertEqual(self.extract(drop_cap("C") + heading)[0], "# Chapter one\n")
        extra = {"word/numbering.xml": numbering(abstract_num("0", level(0)), num("1", "0"))}
        prose, meta = self.extract(drop_cap("F") + list_item("irst item.", "1") + list_item("Second item.", "1"),
                                   extra=extra, relationships=NUMBERING_REL)
        self.assertEqual(prose, "- First item.\n\n- Second item.\n")
        # The drop cap's own properties do not make the paragraph a heading or list item.
        numbered = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
        prose, _ = self.extract(drop_cap(properties='<w:outlineLvl w:val="0"/>' + numbered) + paragraph(STORY),
                                extra=extra, relationships=NUMBERING_REL)
        self.assertEqual(prose, JOINED)

    def test_a_drop_cap_never_joins_across_a_break_or_container(self) -> None:
        sdt = f"<w:sdt><w:sdtPr/><w:sdtContent>{paragraph(STORY)}</w:sdtContent></w:sdt>"
        table = f'<w:tbl><w:tr><w:tc>{paragraph("nce.")}</w:tc></w:tr></w:tbl>'
        cases = {
            "before a table": (drop_cap() + table, "O\n\n[Table]\n\n| nce. |\n\n[/Table]\n"),
            "at a section break": (drop_cap(properties="<w:sectPr/>") + paragraph(STORY),
                                   "O\n\nnce upon a time there was a fox.\nIt ran.\n"),
            "before a content control": (drop_cap() + sdt, "O\n\nnce upon a time there was a fox.\nIt ran.\n"),
            "at the end of a cell": (f'<w:tbl><w:tr><w:tc>{drop_cap()}</w:tc><w:tc>{paragraph("nce.")}</w:tc></w:tr></w:tbl>',
                                     "[Table]\n\n| O | nce. |\n\n[/Table]\n"),
            "at the end of a text box": (anchored("Box:", modern_text_box(drop_cap())) + paragraph(STORY),
                                         "Box:\n\n[Text box]\n\nO\n\n[/Text box]\n\n"
                                         "nce upon a time there was a fox.\nIt ran.\n"),
            "at the end of the story": (paragraph("First.") + drop_cap() + "<w:sectPr/>", "First.\n\nO\n"),
        }
        for case, (body, expected) in cases.items():
            with self.subTest(case=case):
                self.assertEqual(self.extract(body)[0], expected)

    def test_a_drop_cap_joins_inside_a_cell_note_header_and_text_box(self) -> None:
        # A one-line cell keeps its row on one line.
        cell = f'<w:tbl><w:tr><w:tc>{drop_cap()}{paragraph("nce upon a time.")}</w:tc></w:tr></w:tbl>'
        self.assertEqual(self.extract(cell)[0], "[Table]\n\n| Once upon a time. |\n\n[/Table]\n")
        boxed = anchored("Box:", modern_text_box(drop_cap() + paragraph(STORY)))
        self.assertEqual(self.extract(boxed)[0],
                         "Box:\n\n[Text box]\n\nOnce upon a time there was a fox.\nIt ran.\n\n[/Text box]\n")
        footnotes = (f'<w:footnotes xmlns:w="{W}"><w:footnote w:id="1">{drop_cap("N")}{paragraph("oted.")}'
                     '</w:footnote></w:footnotes>')
        header = f'<w:hdr xmlns:w="{W}">{drop_cap("H")}{paragraph("eader.")}</w:hdr>'
        relationships = (f'<Relationship Id="footnotes" Type="{R}/footnotes" Target="footnotes.xml"/>'
                         f'<Relationship Id="headerRef" Type="{R}/header" Target="header1.xml"/>')
        body = ('<w:p><w:r><w:t>Body.</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'
                '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>')
        prose, _ = self.extract(body, extra={"word/footnotes.xml": footnotes, "word/header1.xml": header},
                                relationships=relationships)
        self.assertEqual(prose, "[Header]\n\nHeader.\n\n[/Header]\n\nBody.[^footnote]\n\n"
                         "[Footnote]\n\nNoted.\n\n[/Footnote]\n")

    def test_a_comment_starting_in_the_drop_cap_anchors_on_the_joined_text(self) -> None:
        cap = drop_cap(content=start("1") + '<w:r><w:t>O</w:t></w:r>')
        body = cap + f'<w:p>{run("nce upon")}{end("1")}{run(" a time.")}</w:p>'
        prose, meta = self.extract(body, extra={"word/comments.xml": comments_part({"1": "Check."})},
                                   relationships=COMMENTS_REL)
        self.assertEqual(prose, "Once upon a time.\n")
        (comment,) = [entry for entry in meta["review"] if entry["kind"] == "comment"]
        self.assertEqual(comment["anchor"], "Once upon")

    def test_a_drop_cap_with_a_deleted_mark_is_one_chain(self) -> None:
        cap = drop_cap(properties=mark())
        self.assertEqual(self.extract(cap + paragraph(STORY))[0], JOINED)
        prose, _ = self.extract(drop_cap() + marked("nce upon a time ") + paragraph("there was a fox."))
        self.assertEqual(prose, "Once upon a time there was a fox.\n")

    def test_documents_without_a_drop_cap_match_v0_1_12(self) -> None:
        # Ordinary frames, dropCap="none", tracked joins and comments: companions unchanged.
        body = (drop_cap(value=None) + paragraph(STORY) + drop_cap(value="none") + paragraph(STORY)
                + marked("Joined ") + paragraph("text.")
                + f'<w:p>{start("1")}{run("Commented")}{end("1")}</w:p>'
                + f'<w:tbl><w:tr><w:tc>{paragraph("Cell.")}</w:tc></w:tr></w:tbl>')
        make_docx(self.path, body, extra={"word/comments.xml": comments_part({"1": "Check."})},
                  relationships=COMMENTS_REL)
        self.assertEqual(extract_outputs(self.path), FRAMED_V0_1_12)


# Recorded with v0.1.12 (main 7fd7865); see test_documents_without_a_drop_cap_match_v0_1_12.
FRAMED_V0_1_12 = {
    ".prose.md": "87c205e4ca6b0b720801ee979b3be687d2dec9642daa75ab8c15bef2379939a3",
    ".meta.json": "91a22bf297542e4a55dc4180bb43112c1fc7040fecbe00b751dbeb99d25649a2",
}


class DropCapReviewTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-dropcap-review-")
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.env = {**os.environ}
        self.env["PYTHONPATH"] = os.pathsep.join((str(PROJECT / "src"), self.env.get("PYTHONPATH", "")))

    def review(self, *args: str) -> str:
        result = subprocess.run([sys.executable, "-m", "pilcrow", "review", *args, "old.docx", "new.docx"],
                                cwd=self.root, env=self.env, capture_output=True, timeout=30)
        self.assertEqual(result.returncode, 1, result)
        self.assertEqual(result.stderr, b"")
        return result.stdout.decode("utf-8")

    def test_editing_the_first_word_is_one_changed_sentence(self) -> None:
        make_docx(self.root / "old.docx", drop_cap() + paragraph(STORY))
        make_docx(self.root / "new.docx", drop_cap() + paragraph("ne day upon a time there was a fox. It ran."))
        report = self.review()
        self.assertIn("\n-Once upon a time there was a fox.\n+One day upon a time there was a fox.\n It ran.\n",
                      report)
        changed = [line for line in report.split("\n") if line.startswith(("-", "+")) and line[:3] not in {"---", "+++"}]
        self.assertEqual(len(changed), 2, report)
        marked_report = self.review("--word-diff")
        self.assertIn("\n~ [-Once-]{+One day+} upon a time there was a fox.\n", marked_report)


if __name__ == "__main__":
    unittest.main()
