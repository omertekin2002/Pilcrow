"""Tables in prose: a row whose cells are each one line is one line (issue #111).

Run with ``python -m unittest discover -s tests -v`` from the project root.
"""

from __future__ import annotations

import hashlib
import itertools
import json
import os
import subprocess
import sys
import tempfile
import unittest
import unittest.mock
from pathlib import Path

try:
    from .test_cli import (
        CHART_REL,
        DIAGRAM_RELS,
        NUMBERING_REL,
        PLAN,
        PROJECT,
        abstract_num,
        anchored,
        chart,
        chart_parts,
        level,
        list_item,
        make_docx,
        modern_text_box,
        note_ref,
        noted_docx,
        num,
        numbering,
        object_parts,
        paragraph,
        quarterly,
        run,
        smartart,
        tracked_row,
    )
except ImportError:  # discovered with -s tests: the directory itself is on sys.path
    from test_cli import (  # type: ignore[no-redef]
        CHART_REL,
        DIAGRAM_RELS,
        NUMBERING_REL,
        PLAN,
        PROJECT,
        abstract_num,
        anchored,
        chart,
        chart_parts,
        level,
        list_item,
        make_docx,
        modern_text_box,
        note_ref,
        noted_docx,
        num,
        numbering,
        object_parts,
        paragraph,
        quarterly,
        run,
        smartart,
        tracked_row,
    )


def cell(content: str = "", *, span: str | None = None, merge: str | None = None, text: str | None = None) -> str:
    """A w:tc holding ``content`` (raw block XML), or one paragraph of ``text``."""
    props = ""
    if span is not None:
        props += f'<w:gridSpan w:val="{span}"/>'
    if merge is not None:
        props += "<w:vMerge/>" if merge == "" else f'<w:vMerge w:val="{merge}"/>'
    body = paragraph(text) if text is not None else content or "<w:p/>"
    return f"<w:tc>{f'<w:tcPr>{props}</w:tcPr>' if props else ''}{body}</w:tc>"


def row(*cells: str) -> str:
    """A w:tr; plain strings are one-paragraph cells."""
    return "<w:tr>" + "".join(c if c.startswith("<w:tc") else cell(text=c) for c in cells) + "</w:tr>"


def table(*rows: str) -> str:
    return "<w:tbl>" + "".join(rows) + "</w:tbl>"


SCHEDULE = [("Item", "Qty", "Price"), *((f"Item {letter}", str(10 + n), str(100 + n)) for n, letter in enumerate("ABCDEFGH"))]


def schedule(rows: list[tuple[str, ...]] = SCHEDULE) -> str:
    """A 9 × 3 price schedule, between two paragraphs."""
    return paragraph("Price schedule.") + table(*(row(*r) for r in rows)) + paragraph("Payment is due in 30 days.")


def prose_of(body: str, **kwargs: object) -> str:
    from pilcrow.extract import extract

    with tempfile.TemporaryDirectory(prefix="pilcrow-tables-") as temp:
        path = Path(temp) / "doc.docx"
        make_docx(path, body, **kwargs)  # type: ignore[arg-type]
        return extract(path).prose


class FlatRowTests(unittest.TestCase):
    def test_single_line_rows_are_lines(self) -> None:
        prose = prose_of(table(row("A", "10"), row("B", "20")))
        self.assertEqual(prose, "[Table]\n\n| A | 10 |\n| B | 20 |\n\n[/Table]\n")

    def test_the_schedule_is_one_line_per_row(self) -> None:
        prose = prose_of(schedule())
        self.assertEqual(prose, "Price schedule.\n\n[Table]\n\n| Item | Qty | Price |\n"
                         + "".join(f"| Item {letter} | {10 + n} | {100 + n} |\n" for n, letter in enumerate("ABCDEFGH"))
                         + "\n[/Table]\n\nPayment is due in 30 days.\n")

    def test_a_headed_cell_is_one_line(self) -> None:
        heading = paragraph("Total", '<w:pPr><w:pStyle w:val="Heading2"/></w:pPr>')
        self.assertEqual(prose_of(table(row(cell(heading), "9"))), "[Table]\n\n| ## Total | 9 |\n\n[/Table]\n")

    def test_empty_paragraphs_do_not_make_a_block(self) -> None:
        # Empty paragraphs show nothing in prose, so a cell with one text paragraph is still one line.
        content = "<w:p/>" + paragraph("A") + "<w:p/>"
        self.assertEqual(prose_of(table(row(cell(content), cell()))), "[Table]\n\n| A | (empty) |\n\n[/Table]\n")

    def test_a_row_without_cells_keeps_its_markers(self) -> None:
        self.assertEqual(prose_of(table("<w:tr/>", row("A"))), "[Table]\n\n[Row]\n\n[/Row]\n\n| A |\n\n[/Table]\n")

    def test_content_controls_are_unwrapped(self) -> None:
        wrapped = f"<w:sdt><w:sdtContent>{row('A', 'B')}</w:sdtContent></w:sdt>"
        self.assertEqual(prose_of(table(wrapped, row("C", "D"))), "[Table]\n\n| A | B |\n| C | D |\n\n[/Table]\n")


class BlockRowTests(unittest.TestCase):
    """Rows with a cell that is not one line keep [Row], [Cell] and [/Row]; flat rows beside them are lines."""

    def assert_block(self, content: str, block: str, *, noted: bool = False, **kwargs: object) -> None:
        body = table(row("Head", "Note"), row("Plain", cell(content)), row("Tail", "End"))
        prose = self.noted(body) if noted else prose_of(body, **kwargs)
        self.assertEqual(prose, "[Table]\n\n| Head | Note |\n\n[Row]\n\n[Cell]\n\nPlain\n\n[Cell]\n\n"
                                f"{block}\n\n[/Row]\n\n| Tail | End |\n\n[/Table]\n")

    def noted(self, body: str) -> str:
        from pilcrow.extract import extract

        with tempfile.TemporaryDirectory(prefix="pilcrow-tables-") as temp:
            path = Path(temp) / "doc.docx"
            noted_docx(path, body, [("1", "Note text.")])
            return extract(path).prose

    def test_two_sentences(self) -> None:
        self.assert_block(paragraph("One. Two."), "One.\nTwo.")

    def test_two_paragraphs(self) -> None:
        self.assert_block(paragraph("One") + paragraph("Two"), "One\n\nTwo")

    def test_an_explicit_line_break(self) -> None:
        self.assert_block(f"<w:p>{run('One')}<w:r><w:br/></w:r>{run('two')}</w:p>", "One\ntwo")
        # Trailing breaks and breaks inside headings still keep the row in block layout.
        self.assert_block(f"<w:p>{run('One')}<w:r><w:br/></w:r></w:p>", "One")
        self.assert_block(
            f'<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr>{run("One")}<w:r><w:br/></w:r>{run("two")}</w:p>',
            "## One two",
        )
        # A break inside a tracked deletion is not visible and leaves the row flat.
        deleted_break = f'<w:p>{run("One")}<w:del w:id="1" w:author="Rev"><w:r><w:br/></w:r></w:del></w:p>'
        self.assertEqual(prose_of(table(row(cell(deleted_break), "x"))), "[Table]\n\n| One | x |\n\n[/Table]\n")

    def test_a_list_item(self) -> None:
        parts = {"word/numbering.xml": numbering(abstract_num("0", level()), num("1", "0"))}
        self.assert_block(list_item("Item", "1"), "- Item", extra=parts, relationships=NUMBERING_REL)

    def test_a_nested_table(self) -> None:
        self.assert_block(table(row("x", "y")) + "<w:p/>", "[Table]\n\n| x | y |\n\n[/Table]")

    def test_a_footnote(self) -> None:
        self.assert_block(f"<w:p>{run('Claim.')}{note_ref('1')}</w:p>",
                          "Claim.[^footnote]\n\n[Footnote]\n\nNote text.\n\n[/Footnote]", noted=True)

    def test_a_text_box(self) -> None:
        self.assert_block(anchored("Anchor.", modern_text_box(paragraph("Boxed."))),
                          "Anchor.\n\n[Text box]\n\nBoxed.\n\n[/Text box]")

    def test_a_chart(self) -> None:
        block = prose_of(f"<w:p>{run('Results.')}<w:r>{chart('chart')}</w:r></w:p>",
                         extra=chart_parts(quarterly()), relationships=CHART_REL).rstrip("\n")
        self.assertIn("\n\n[Chart]\n\n", block)
        self.assert_block(f"<w:p>{run('Results.')}<w:r>{chart('chart')}</w:r></w:p>", block,
                          extra=chart_parts(quarterly()), relationships=CHART_REL)

    def test_a_diagram(self) -> None:
        parts = {**object_parts(), "word/diagrams/data1.xml": PLAN}
        block = prose_of(f"<w:p>{run('Plan.')}<w:r>{smartart('dgmData')}</w:r></w:p>",
                         extra=parts, relationships=DIAGRAM_RELS).rstrip("\n")
        self.assertIn("\n\n[Diagram]\n\n", block)
        self.assert_block(f"<w:p>{run('Plan.')}<w:r>{smartart('dgmData')}</w:r></w:p>", block,
                          extra=parts, relationships=DIAGRAM_RELS)

    def test_a_flat_inner_table_renders_its_rows_as_lines(self) -> None:
        inner = table(row("x", "1"), row("y", "2"))
        prose = prose_of(table(row(cell(paragraph("Inner:") + inner + "<w:p/>"), "Side")))
        self.assertEqual(prose, "[Table]\n\n[Row]\n\n[Cell]\n\nInner:\n\n[Table]\n\n| x | 1 |\n| y | 2 |\n\n[/Table]\n\n"
                                "[Cell]\n\nSide\n\n[/Row]\n\n[/Table]\n")

    def test_a_second_sentence_switches_only_its_own_row(self) -> None:
        before = prose_of(table(row("A", "One."), row("B", "Two.")))
        after = prose_of(table(row("A", "One. More."), row("B", "Two.")))
        self.assertEqual(before, "[Table]\n\n| A | One. |\n| B | Two. |\n\n[/Table]\n")
        self.assertEqual(after, "[Table]\n\n[Row]\n\n[Cell]\n\nA\n\n[Cell]\n\nOne.\nMore.\n\n[/Row]\n\n"
                                "| B | Two. |\n\n[/Table]\n")

    def test_merged_cells_in_a_block_row_keep_their_labels(self) -> None:
        prose = prose_of(table(row(cell(text="A", span="2", merge="restart"), cell(paragraph("x") + paragraph("y")))))
        self.assertEqual(prose, "[Table]\n\n[Row]\n\n[Cell span=2 vertical-merge=restart]\n\nA\n\n[Cell]\n\nx\n\ny\n\n"
                                "[/Row]\n\n[/Table]\n")


class InjectiveTests(unittest.TestCase):
    """Different cells never give the same row line."""

    def test_delimiters_and_backslashes_are_escaped(self) -> None:
        lines = {text: prose_of(table(row(text))) for text in ("|", "\\|", "\\", "\\\\", "a | b", "a \\| b")}
        self.assertEqual(lines["|"], "[Table]\n\n| \\| |\n\n[/Table]\n")
        self.assertEqual(lines["\\|"], "[Table]\n\n| \\\\\\| |\n\n[/Table]\n")
        self.assertEqual(lines["\\"], "[Table]\n\n| \\\\ |\n\n[/Table]\n")
        self.assertEqual(len(set(lines.values())), len(lines), lines)
        # One cell holding a pipe never reads as two cells.
        self.assertNotEqual(prose_of(table(row("a | b"))), prose_of(table(row("a", "b"))))

    def test_merges_always_change_prose(self) -> None:
        variants = {
            "none": cell(text="Total"),
            "span 2": cell(text="Total", span="2"),
            "span 3": cell(text="Total", span="3"),
            "restart": cell(text="Total", merge="restart"),
            "continue": cell(text="Total", merge="continue"),
            "bare vMerge": cell(text="Total", merge=""),
            "span and restart": cell(text="Total", span="2", merge="restart"),
            "prefix-like text": cell(text="[span=2] Total"),
            "merge-like text": cell(text="[vertical-merge=continue] Total"),
            "escaped prefix-like text": cell(text="\\[span=2] Total"),
        }
        lines = {name: prose_of(table(row(c, "x"))) for name, c in variants.items()}
        self.assertEqual(lines["span 2"], "[Table]\n\n| [span=2] Total | x |\n\n[/Table]\n")
        self.assertEqual(lines["continue"], "[Table]\n\n| [vertical-merge=continue] Total | x |\n\n[/Table]\n")
        # Word writes a continued cell as a bare w:vMerge, which reads as continue.
        self.assertEqual(lines["bare vMerge"], lines["continue"])
        self.assertEqual(lines["span and restart"], "[Table]\n\n| [span=2] [vertical-merge=restart] Total | x |\n\n[/Table]\n")
        self.assertEqual(lines["prefix-like text"], "[Table]\n\n| \\[span=2] Total | x |\n\n[/Table]\n")
        del lines["bare vMerge"]
        self.assertEqual(len(set(lines.values())), len(lines), lines)
        empty = prose_of(table(row(cell(merge="continue"), "x")))
        self.assertEqual(empty, "[Table]\n\n| [vertical-merge=continue] (empty) | x |\n\n[/Table]\n")

    def test_an_empty_cell_reads_as_before(self) -> None:
        # An empty cell and a cell holding "(empty)" read the same, in a row line as in a block.
        self.assertEqual(prose_of(table(row(cell(), "x"))), prose_of(table(row("(empty)", "x"))))
        self.assertEqual(prose_of(table(row(cell(), "x"))), "[Table]\n\n| (empty) | x |\n\n[/Table]\n")

    def test_row_lines_decode_to_their_cells(self) -> None:
        from pilcrow.extract import row_line

        texts = ["a", "(empty)", "|", "\\", "\\|", "|\\", " | ", "]", "[span=2] a", "[vertical-merge=x] a",
                 "\\[span=2] a", "[span=", "a]b", "x \\ | y"]
        values = [None, "", "2", "2]", "] [", "a|b", "\\"]
        cells = [(span, merge, text) for span in values for merge in values[:4] for text in texts]
        few = [(span, merge, text) for span in values[:3] for merge in values[:3] for text in texts]
        seen: dict[str, object] = {}
        for combo in [*([c] for c in cells), *(list(pair) for pair in itertools.product(few, repeat=2))]:
            line = row_line(combo)
            self.assertNotIn(line, seen, (combo, seen.get(line)))
            seen[line] = combo
            self.assertEqual(decode(line), combo)

def decode(line: str) -> list[tuple[str | None, str | None, str]]:
    """Read a row line back into its cells, failing on anything row_line cannot write."""
    assert line.startswith("| ") and line.endswith(" |"), line
    pieces: list[str] = []
    current, index, inner = "", 0, line[1:-1]
    while index < len(inner):
        char = inner[index]
        if char == "\\":
            current += inner[index:index + 2]
            index += 2
            continue
        if char == "|":
            pieces.append(current)
            current = ""
        else:
            current += char
        index += 1
    pieces.append(current)
    cells = []
    for piece in pieces:
        assert piece.startswith(" ") and piece.endswith(" "), piece
        text = piece[1:-1]
        found: list[str | None] = []
        for name in ("[span=", "[vertical-merge="):
            if not text.startswith(name):
                found.append(None)
                continue
            value, index = "", len(name)
            while text[index] != "]":
                if text[index] == "\\":
                    assert text[index + 1] in "\\|]", text
                    index += 1
                value += text[index]
                index += 1
            assert text[index + 1] == " ", text
            found.append(value)
            text = text[index + 2:]
        if text.startswith("\\["):
            text = text[1:]
        else:
            assert not text.startswith(("[span=", "[vertical-merge=")), text
        plain, index = "", 0
        while index < len(text):
            if text[index] == "\\":
                assert text[index + 1] in "\\|", text
                index += 1
            plain += text[index]
            index += 1
        cells.append((found[0], found[1], plain))
    return cells


class ChurnTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-tables-")
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def outputs(self, name: str, body: str, **kwargs: object) -> dict[str, str]:
        from pilcrow.extract import extract

        path = self.root / name
        make_docx(path, body, **kwargs)  # type: ignore[arg-type]
        return {key: hashlib.sha256(data).hexdigest() for key, data in extract(path).outputs().items()}

    def test_documents_without_tables_match_v0_1_11(self) -> None:
        # Hashes of the companions `uvx --from pilcrow-docx==0.1.11 pilcrow export` writes for this document.
        parts = {"word/numbering.xml": numbering(abstract_num("0", level()), num("1", "0"))}
        body = (paragraph("Results", '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>')
                + paragraph("Dr. Kaya measured 3.14 units. The control was unchanged.")
                + paragraph("Pipes | and \\ backslashes stay as typed.")
                + list_item("Review the result.", "1") + list_item("Then the next.", "1", 1)
                + f"<w:p>{run('One')}<w:r><w:br/></w:r>{run('two')}</w:p>"
                + paragraph("| A | 10 |"))
        self.assertEqual(self.outputs("plain.docx", body, extra=parts, relationships=NUMBERING_REL), PLAIN_V0_1_11)

    def test_a_repack_changes_nothing(self) -> None:
        body = schedule() + table(row(cell(text="Total", span="2"), "x"), row(cell(paragraph("a") + paragraph("b")), "y"))
        self.assertEqual(self.outputs("a.docx", body), self.outputs("b.docx", body, churn=True))


# Recorded from v0.1.11 from PyPI; see test_documents_without_tables_match_v0_1_11.
PLAIN_V0_1_11 = {
    ".prose.md": "221f29dc0d10513182e73c7a5859de15ea07c1f356e78f3c0c3a2b03d4a8e89a",
    ".meta.json": "1a665302c601118dd53dcc39e9ecf3e3d8dccfea285cf2db65b77c417d52ea3d",
}


class ReviewTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-tables-")
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.env = {**os.environ}
        self.env["PYTHONPATH"] = os.pathsep.join((str(PROJECT / "src"), self.env.get("PYTHONPATH", "")))

    def run_tool(self, *args: str, code: int = 0) -> str:
        result = subprocess.run(args, cwd=self.root, env=self.env, capture_output=True, timeout=30)
        self.assertEqual(result.returncode, code, f"args={args!r}\nstdout={result.stdout!r}\nstderr={result.stderr!r}")
        return result.stdout.decode("utf-8")

    def pilcrow(self, *args: str, code: int = 0) -> str:
        return self.run_tool(sys.executable, "-m", "pilcrow", *args, code=code)

    def review(self, old: str, new: str, *flags: str) -> list[str]:
        """The changed lines (-, +, ~) of the prose section of reviewing ``old`` -> ``new``."""
        make_docx(self.root / "old.docx", old)
        make_docx(self.root / "new.docx", new)
        report = self.pilcrow("review", *flags, "old.docx", "new.docx", code=1)
        prose = next(block for block in report.split("\n\n") if block.startswith("Prose:"))
        return [line for line in prose.split("\n")[1:] if line[:1] in "-+~" and not line.startswith(("---", "+++"))]

    def test_a_changed_cell_is_one_row_line(self) -> None:
        edited = [r if r[0] != "Item D" else ("Item D", "99", r[2]) for r in SCHEDULE]
        self.assertEqual(self.review(schedule(), schedule(edited)), ["-| Item D | 13 | 103 |", "+| Item D | 99 | 103 |"])
        self.assertEqual(self.review(schedule(), schedule(edited), "--word-diff"), ["~ | Item D | [-13-]{+99+} | 103 |"])

    def test_an_inserted_or_deleted_row_is_one_line(self) -> None:
        inserted = [*SCHEDULE[:2], ("Item A2", "1.5", "150"), *SCHEDULE[2:]]
        deleted = [r for r in SCHEDULE if r[0] != "Item E"]
        for flags in ((), ("--word-diff",)):
            with self.subTest(flags=flags):
                self.assertEqual(self.review(schedule(), schedule(inserted), *flags), ["+| Item A2 | 1.5 | 150 |"])
                self.assertEqual(self.review(schedule(), schedule(deleted), *flags), ["-| Item E | 14 | 104 |"])

    def test_a_tracked_row_deletion_stays_out_of_prose(self) -> None:
        cells = "<w:tc><w:p><w:del w:id=\"2\" w:author=\"Rev\"><w:r><w:delText>B</w:delText></w:r></w:del></w:p></w:tc>"
        old = table(row("A"), row("B"))
        new = table(row("A"), tracked_row("del", cells))
        self.assertEqual(self.review(old, new), ["-| B |"])
        self.assertEqual(prose_of(new), "[Table]\n\n| A |\n\n[/Table]\n")

    def test_an_unrelated_row_replaced_in_place_is_not_paired(self) -> None:
        old = table(row("Head", "Qty"), row("A", "10"), row("Tail", "0"))
        new = table(row("Head", "Qty"), row("B", "20"), row("Tail", "0"))
        self.assertEqual(self.review(old, new, "--word-diff"), ["-| A | 10 |", "+| B | 20 |"])

    def test_git_diff_of_the_companion(self) -> None:
        self.run_tool("git", "init", "-q")
        for key, value in (("user.name", "Pilcrow Test"), ("user.email", "pilcrow@example.invalid"),
                           ("commit.gpgsign", "false")):
            self.run_tool("git", "config", key, value)
        source = self.root / "sched.docx"
        companion = ".pilcrow/sched.docx.prose.md"
        make_docx(source, schedule())
        self.pilcrow("export", "sched.docx")
        self.run_tool("git", "add", "-A")
        self.run_tool("git", "commit", "-q", "-m", "schedule")

        def changed(rows: list[tuple[str, ...]]) -> list[str]:
            make_docx(source, schedule(rows))
            self.pilcrow("export", "sched.docx")
            diff = self.run_tool("git", "diff", "--", companion)
            self.run_tool("git", "checkout", "-q", "--", ".")
            return [line for line in diff.splitlines() if line[:1] in "-+" and not line.startswith(("---", "+++"))]

        edited = [r if r[0] != "Item D" else ("Item D", "12", r[2]) for r in SCHEDULE]
        self.assertEqual(changed(edited), ["-| Item D | 13 | 103 |", "+| Item D | 12 | 103 |"])
        inserted = [*SCHEDULE[:2], ("Item A2", "1.5", "150"), *SCHEDULE[2:]]
        self.assertEqual(changed(inserted), ["+| Item A2 | 1.5 | 150 |"])
        self.assertEqual(changed([r for r in SCHEDULE if r[0] != "Item E"]), ["-| Item E | 14 | 104 |"])


def skipping_row(*cells: str, before: str | None = None, after: str | None = None, extra: str = "") -> str:
    """A w:tr whose w:trPr skips ``before`` grid columns before its cells and ``after`` after them,
    as Word writes a row that starts or ends part-way across the table; plain strings are
    one-paragraph cells."""
    props = extra
    if before is not None:
        props += f'<w:gridBefore w:val="{before}"/>'
    if after is not None:
        props += f'<w:gridAfter w:val="{after}"/>'
    return f"<w:tr><w:trPr>{props}</w:trPr>" + row(*cells)[len("<w:tr>"):]


# One empty cell as a LibreOffice save writes it for a skipped grid column: no gridSpan or vMerge.
SAVED_EMPTY = ('<w:tc><w:tcPr><w:tcW w:w="2160" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:pStyle w:val="TableContents"/>'
               '<w:rPr></w:rPr></w:pPr><w:r><w:rPr></w:rPr></w:r></w:p></w:tc>')


def saved_row(*cells: str, before: int = 0, after: int = 0) -> str:
    """The LibreOffice re-save of skipping_row: an empty w:trPr and an explicit empty w:tc per skipped column."""
    return "<w:tr><w:trPr></w:trPr>" + SAVED_EMPTY * before + row(*cells)[len("<w:tr>"):-len("</w:tr>")] + SAVED_EMPTY * after + "</w:tr>"


GRID = "<w:tblGrid>" + '<w:gridCol w:w="2160"/>' * 4 + "</w:tblGrid>"


def gridded(*rows: str, grid: str = GRID) -> str:
    return f'<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>{grid}' + "".join(rows) + "</w:tbl>"


HEADINGS = row("Name", "Date", "Place", "Note")


class SkippedGridColumnTests(unittest.TestCase):
    """A row that starts or ends part-way across the table (w:gridBefore, w:gridAfter) shows an
    (empty) cell per skipped grid column, as its LibreOffice re-save does (issue #192)."""

    def outputs(self, body: str) -> dict[str, bytes]:
        from pilcrow.extract import extract

        with tempfile.TemporaryDirectory(prefix="pilcrow-tables-") as temp:
            path = Path(temp) / "doc.docx"
            make_docx(path, body)
            return extract(path).outputs()

    def assert_same_as_saved(self, word: str, saved: str) -> None:
        self.assertEqual(self.outputs(word), self.outputs(saved))

    def test_flat_rows_show_their_skipped_columns(self) -> None:
        word = gridded(HEADINGS, skipping_row("Ankara", "2020", "x", before="1"),
                       skipping_row("Only", before="2", after="1"), skipping_row("A", "B", after="2"))
        self.assertEqual(prose_of(word), "[Table]\n\n| Name | Date | Place | Note |\n| (empty) | Ankara | 2020 | x |\n"
                                         "| (empty) | (empty) | Only | (empty) |\n| A | B | (empty) | (empty) |\n\n[/Table]\n")

    def test_flat_rows_match_their_libreoffice_save(self) -> None:
        cases = [(skipping_row("Ankara", "2020", "x", before="1"), saved_row("Ankara", "2020", "x", before=1)),
                 (skipping_row("Only", before="2", after="1"), saved_row("Only", before=2, after=1)),
                 (skipping_row("A", "B", after="2"), saved_row("A", "B", after=2))]
        for word, saved in cases:
            with self.subTest(saved=saved):
                self.assert_same_as_saved(gridded(HEADINGS, word), gridded(HEADINGS, saved))
        self.assert_same_as_saved(gridded(HEADINGS, *(w for w, _ in cases)), gridded(HEADINGS, *(s for _, s in cases)))

    def test_block_rows_show_their_skipped_columns(self) -> None:
        two = cell(paragraph("One") + paragraph("Two"))
        word = gridded(HEADINGS, skipping_row(two, "x", before="1", after="1"))
        self.assertEqual(prose_of(word), "[Table]\n\n| Name | Date | Place | Note |\n\n[Row]\n\n[Cell]\n\n(empty)\n\n"
                                         "[Cell]\n\nOne\n\nTwo\n\n[Cell]\n\nx\n\n[Cell]\n\n(empty)\n\n[/Row]\n\n[/Table]\n")
        self.assert_same_as_saved(word, gridded(HEADINGS, saved_row(two, "x", before=1, after=1)))

    def test_merged_cells_keep_their_prefixes(self) -> None:
        word = gridded(HEADINGS, skipping_row(cell(text="Wide", span="2"), before="1", after="1"))
        self.assertEqual(prose_of(word), "[Table]\n\n| Name | Date | Place | Note |\n| (empty) | [span=2] Wide | (empty) |\n\n[/Table]\n")

    def test_a_tracked_row_formatting_change_is_ignored(self) -> None:
        change = '<w:trPrChange w:id="5" w:author="Rev"><w:trPr><w:gridBefore w:val="2"/></w:trPr></w:trPrChange>'
        plain = prose_of(gridded(HEADINGS, row("A", "B")))
        self.assertEqual(prose_of(gridded(HEADINGS, skipping_row("A", "B", extra=change))), plain)
        # The row's own value still counts beside the change.
        self.assertIn("| (empty) | A | B |\n", prose_of(gridded(HEADINGS, skipping_row("A", "B", before="1", extra=change))))

    def test_invalid_values_are_ignored(self) -> None:
        plain = self.outputs(gridded(HEADINGS, row("A", "B")))
        for value in ("0", "-1", "abc", "", "1.5", "+1", "\u0661", " 1"):
            with self.subTest(value=value):
                self.assertEqual(self.outputs(gridded(HEADINGS, skipping_row("A", "B", before=value, after=value))), plain)
        missing = '<w:gridBefore/><w:gridAfter/>'
        self.assertEqual(self.outputs(gridded(HEADINGS, skipping_row("A", "B", extra=missing))), plain)

    def test_leading_zeros_count(self) -> None:
        self.assertIn("| (empty) | A |\n", prose_of(gridded(HEADINGS, skipping_row("A", before="01"))))

    def test_huge_values_are_capped_at_the_grid(self) -> None:
        for value in ("1000000", "9" * 5000):
            with self.subTest(digits=len(value)):
                prose = prose_of(gridded(HEADINGS, skipping_row("A", before=value, after=value)))
                self.assertIn("| " + "(empty) | " * 4 + "A | " + "(empty) | " * 3 + "(empty) |\n", prose)

    def test_without_a_grid_the_cap_is_63_columns(self) -> None:
        from pilcrow.extract import MAX_SKIPPED_GRID_COLUMNS

        self.assertEqual(MAX_SKIPPED_GRID_COLUMNS, 63)
        prose = prose_of(table(skipping_row("A", before="1000000")))
        self.assertEqual(prose, "[Table]\n\n| " + "(empty) | " * 63 + "A |\n\n[/Table]\n")
        self.assertEqual(prose_of(gridded(skipping_row("A", before="70"), grid="<w:tblGrid/>")), prose)

    def test_a_document_shows_at_most_max_skipped_grid_cells(self) -> None:
        from pilcrow import extract as module

        with unittest.mock.patch.object(module, "MAX_SKIPPED_GRID_CELLS", 5):
            body = gridded(skipping_row("A", before="2", after="1"), skipping_row("B", before="3", after="2"),
                           skipping_row("C", before="1"))
            with tempfile.TemporaryDirectory(prefix="pilcrow-tables-") as temp:
                path = Path(temp) / "doc.docx"
                make_docx(path, body)
                result = module.extract(path)
        self.assertEqual(result.prose, "[Table]\n\n| (empty) | (empty) | A | (empty) |\n| (empty) | (empty) | B |\n"
                                       "| C |\n\n[/Table]\n")
        self.assertIn(module.SKIPPED_GRID_WARNING, result.metadata["warnings"])
        meta = json.loads(self.outputs(gridded(skipping_row("A", before="1")))[".meta.json"])
        self.assertNotIn(module.SKIPPED_GRID_WARNING, meta["warnings"])

    def test_a_row_without_cells_keeps_its_markers(self) -> None:
        self.assertEqual(prose_of(gridded('<w:tr><w:trPr><w:gridBefore w:val="2"/></w:trPr></w:tr>', row("A"))),
                         "[Table]\n\n[Row]\n\n[/Row]\n\n| A |\n\n[/Table]\n")

    def test_a_tracked_row_insertion_shows_its_skipped_columns(self) -> None:
        inserted = ('<w:tr><w:trPr><w:gridBefore w:val="1"/><w:ins w:id="80" w:author="Rev"/></w:trPr>'
                    + row("A")[len("<w:tr>"):])
        self.assertIn("| (empty) | A |\n", prose_of(gridded(HEADINGS, inserted)))


class PairingTests(unittest.TestCase):
    def test_pipes_do_not_count_toward_similarity(self) -> None:
        from pilcrow.review import pairable, word_marks

        self.assertFalse(pairable("| A | 10 |", "| B | 20 |"))
        self.assertTrue(pairable("| Item D | 10 | 103 |", "| Item D | 12 | 103 |"))
        self.assertEqual(word_marks("| Item D | 10 | 103 |", "| Item D | 12 | 103 |"), "| Item D | [-10-]{+12+} | 103 |")
        # Ordinary lines pair as before.
        self.assertTrue(pairable("The supplier shall deliver.", "The supplier may deliver."))


if __name__ == "__main__":
    unittest.main()
