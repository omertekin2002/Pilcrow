"""Strikethrough, superscript and subscript in metadata and review (issue #162).

Striking a clause, or turning 10⁵ into 105 or H₂O into H2O, leaves the prose unchanged but
changes what the page says, so these run properties are recorded in metadata["formatting"]
and reviewed under "Strikethrough, superscript and subscript".

Run with ``python -m unittest discover -s tests -v`` from the project root.
"""

from __future__ import annotations

import io
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from typing import Any
from unittest.mock import patch
from xml.sax.saxutils import escape

try:
    from .test_cli import (
        NOTES_RELS,
        PROJECT,
        W,
        code,
        complex_field,
        deleted,
        described_picture,
        equation,
        extract_outputs,
        hf_part,
        image_rel,
        make_docx,
        modern_text_box,
        note_ref,
        notes_part,
        rel,
        run,
        sect_pr,
    )
    from .test_review import assert_same_report
except ImportError:  # discovered with -s tests: the directory itself is on sys.path
    from test_cli import (  # type: ignore[no-redef]
        NOTES_RELS,
        PROJECT,
        W,
        code,
        complex_field,
        deleted,
        described_picture,
        equation,
        extract_outputs,
        hf_part,
        image_rel,
        make_docx,
        modern_text_box,
        note_ref,
        notes_part,
        rel,
        run,
        sect_pr,
    )
    from test_review import assert_same_report  # type: ignore[no-redef]

from pilcrow import summary

STYLES_REL = rel("styles", "styles", "styles.xml")
TITLE = "Strikethrough, superscript and subscript"
CLAUSE = "The tenant shall pay rent monthly."


def styled(text: str, properties: str = "", *, rsid: str = "") -> str:
    """A run with ``properties`` (w:rPr children) as direct formatting."""
    rsid_xml = f' w:rsidR="{rsid}"' if rsid else ""
    rpr = f"<w:rPr>{properties}</w:rPr>" if properties else ""
    return f'<w:r{rsid_xml}>{rpr}<w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def para(*runs: str, style: str = "") -> str:
    ppr = f'<w:pPr><w:pStyle w:val="{style}"/></w:pPr>' if style else ""
    return f"<w:p>{ppr}{''.join(runs)}</w:p>"


def char_style(style_id: str, properties: str, *, kind: str = "character", based_on: str = "") -> str:
    based = f'<w:basedOn w:val="{based_on}"/>' if based_on else ""
    return (f'<w:style w:type="{kind}" w:styleId="{style_id}"><w:name w:val="{style_id}"/>{based}'
            f"<w:rPr>{properties}</w:rPr></w:style>")


def styles_part(*styles: str, defaults: str = "") -> str:
    """word/styles.xml with run defaults (w:rPr children), Word's default Normal and Default
    Paragraph Font styles, and ``styles``."""
    return (f'<w:styles xmlns:w="{W}"><w:docDefaults><w:rPrDefault><w:rPr>{defaults}</w:rPr></w:rPrDefault>'
            '<w:pPrDefault/></w:docDefaults>'
            '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
            '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont">'
            '<w:name w:val="Default Paragraph Font"/></w:style>'
            + "".join(styles) + "</w:styles>")


STRIKE = "<w:strike/>"
DSTRIKE = "<w:dstrike/>"
SUP = '<w:vertAlign w:val="superscript"/>'
SUB = '<w:vertAlign w:val="subscript"/>'

# The issue's pairs: (name, before body, after body, expected review lines).
PAIRS = (
    ("struck clause", para(run(CLAUSE)), para(styled(CLAUSE, STRIKE)),
     [f'+ added strikethrough: "{CLAUSE}"']),
    ("double strike", para(run(CLAUSE)), para(styled(CLAUSE, DSTRIKE)),
     [f'+ added double strikethrough: "{CLAUSE}"']),
    ("10⁵ → 105", para(run("The dose is 10"), styled("5", SUP), run(" units.")), para(run("The dose is 105 units.")),
     ['- removed superscript: "5" after "The dose is 10"']),
    ("H₂O → H2O", para(run("H"), styled("2", SUB), run("O")), para(run("H2O")),
     ['- removed subscript: "2" after "H"']),
)


class FormattingMetadataTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-formatting-")
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def extract(self, body: str, *, styles: str | None = None, extra: dict[str, str] | None = None,
                relationships: str = "", name: str = "doc.docx") -> tuple[str, dict[str, Any]]:
        from pilcrow.extract import extract

        parts = dict(extra or {})
        if styles is not None:
            parts["word/styles.xml"] = styles
            relationships += STYLES_REL
        path = self.root / name
        make_docx(path, body, extra=parts, relationships=relationships)
        result = extract(path)
        return result.prose, result.metadata

    def formatting(self, body: str, **kwargs: Any) -> list[dict[str, str]]:
        return list(self.extract(body, **kwargs)[1].get("formatting", []))

    def entries(self, body: str, **kwargs: Any) -> list[tuple[str, str]]:
        return [(e["kind"], e["text"]) for e in self.formatting(body, **kwargs)]

    def test_the_issue_pairs_keep_prose_and_record_the_formatting(self) -> None:
        for name, before, after, _ in PAIRS:
            with self.subTest(name):
                self.assertEqual(self.extract(before, name="a.docx")[0], self.extract(after, name="b.docx")[0])
        self.assertEqual(self.formatting(PAIRS[0][2]),
                         [{"kind": "strikethrough", "text": CLAUSE, "part": "word/document.xml", "before": ""}])
        self.assertEqual(self.formatting(PAIRS[2][1]),
                         [{"kind": "superscript", "text": "5", "part": "word/document.xml", "before": "The dose is 10"}])
        self.assertEqual(self.entries(PAIRS[3][1]), [("subscript", "2")])

    def test_other_formatting_alone_keeps_companions_byte_identical(self) -> None:
        plain = self.root / "plain.docx"
        make_docx(plain, para(run("A bold, italic, underlined, highlighted and red claim.")))
        expected = extract_outputs(plain)
        for properties in ("<w:b/>", "<w:i/>", '<w:u w:val="single"/>', '<w:highlight w:val="yellow"/>',
                           '<w:color w:val="FF0000"/>', '<w:rFonts w:ascii="Courier New"/>', "<w:caps/>",
                           '<w:position w:val="6"/>', '<w:vertAlign w:val="baseline"/>', '<w:strike w:val="0"/>'):
            with self.subTest(properties):
                path = self.root / "formatted.docx"
                make_docx(path, para(styled("A bold, italic, underlined, highlighted and red claim.", properties)))
                self.assertEqual(extract_outputs(path), expected)

    def test_documents_without_these_properties_have_no_formatting_key(self) -> None:
        _, meta = self.extract(para(run("Plain.")), styles=styles_part(char_style("Strong", "<w:b/>")))
        self.assertNotIn("formatting", meta)

    def test_a_span_split_across_runs_is_one_entry(self) -> None:
        body = para(run("Keep. "), styled("The tenant ", STRIKE, rsid="00A1"), '<w:proofErr w:type="spellStart"/>',
                    '<w:bookmarkStart w:id="0" w:name="b"/>', styled("shall pay", STRIKE, rsid="00B2"),
                    '<w:proofErr w:type="spellEnd"/>', '<w:bookmarkEnd w:id="0"/>', '<w:commentRangeStart w:id="1"/>',
                    styled(" rent monthly.", STRIKE + "<w:b/>", rsid="00C3"), '<w:commentRangeEnd w:id="1"/>')
        self.assertEqual(self.formatting(body), [{"kind": "strikethrough", "text": CLAUSE,
                                                  "part": "word/document.xml", "before": "Keep."}])

    def test_strike_and_vertical_alignment_are_spanned_independently(self) -> None:
        body = para(styled("x", STRIKE), styled("2", STRIKE + SUP), styled(" y", STRIKE), styled(" z"))
        self.assertEqual(self.entries(body), [("strikethrough", "x2 y"), ("superscript", "2")])

    def test_whitespace_only_spans_are_dropped(self) -> None:
        self.assertEqual(self.entries(para(run("A"), styled("  ", STRIKE), run("B"), styled(" ", SUP))), [])

    def test_context_is_cut_at_a_word_boundary(self) -> None:
        body = para(run("Antidisestablishment notwithstanding, dose 10"), styled("5", SUP))
        self.assertEqual(self.formatting(body)[0]["before"], "notwithstanding, dose 10")
        self.assertEqual(self.formatting(para(run("  Lead "), styled(" 1st ", SUP)))[0],
                         {"kind": "superscript", "text": "1st", "part": "word/document.xml", "before": "Lead"})

    def test_style_resolution(self) -> None:
        cases = {
            "character style": (para(styled("Gone", '<w:rStyle w:val="Struck"/>')), [("strikethrough", "Gone")]),
            "based-on character style": (para(styled("Gone", '<w:rStyle w:val="Derived"/>')), [("strikethrough", "Gone")]),
            "paragraph style": (para(run("Gone"), style="StruckPara"), [("strikethrough", "Gone")]),
            "paragraph and character styles cancel out": (
                para(styled("Kept", '<w:rStyle w:val="Struck"/>'), style="StruckPara"), []),
            "direct strike off over a style": (
                para(styled("Kept", '<w:rStyle w:val="Struck"/><w:strike w:val="0"/>')), []),
            "direct strike on over cancelling styles": (
                para(styled("Gone", '<w:rStyle w:val="Struck"/><w:strike w:val="true"/>'), style="StruckPara"),
                [("strikethrough", "Gone")]),
            "baseline over a superscript style": (
                para(styled("1", '<w:rStyle w:val="Raised"/><w:vertAlign w:val="baseline"/>')), []),
            "superscript style": (para(styled("1", '<w:rStyle w:val="Raised"/>')), [("superscript", "1")]),
            "strike in a style and its based-on style cancels out": (
                para(styled("Kept", '<w:rStyle w:val="Restruck"/>')), []),
            "three strikes in a chain toggle back on": (
                para(styled("Gone", '<w:rStyle w:val="Restruck"/>'), style="StruckPara"), [("strikethrough", "Gone")]),
            "double strike in both styles stays on": (
                para(styled("Void", '<w:rStyle w:val="Double"/>'), style="DoublePara"),
                [("double strikethrough", "Void")]),
            "double strike off in a character style beats the paragraph style": (
                para(styled("Kept", '<w:rStyle w:val="NoDouble"/>'), style="DoublePara"), []),
            "character style beats paragraph style": (
                para(styled("2", '<w:rStyle w:val="Lowered"/>'), style="RaisedPara"), [("subscript", "2")]),
        }
        styles = styles_part(char_style("Struck", STRIKE), char_style("Derived", "<w:b/>", based_on="Struck"),
                             char_style("StruckPara", STRIKE, kind="paragraph", based_on="Normal"),
                             char_style("Raised", SUP), char_style("Lowered", SUB),
                             char_style("RaisedPara", SUP, kind="paragraph"),
                             char_style("Restruck", STRIKE, based_on="Struck"),
                             char_style("Double", DSTRIKE), char_style("NoDouble", '<w:dstrike w:val="0"/>'),
                             char_style("DoublePara", DSTRIKE, kind="paragraph"))
        for name, (body, expected) in cases.items():
            with self.subTest(name):
                self.assertEqual(self.entries(body, styles=styles), expected)

    def test_doc_defaults_and_the_default_paragraph_style(self) -> None:
        self.assertEqual(self.entries(para(run("Up")), styles=styles_part(defaults=SUP)), [("superscript", "Up")])
        styles = styles_part(defaults=SUP).replace('<w:name w:val="Normal"/>', f'<w:name w:val="Normal"/><w:rPr>{SUB}</w:rPr>')
        self.assertEqual(self.entries(para(run("Down")), styles=styles), [("subscript", "Down")])
        # A strike set in the defaults and again in a style toggles off.
        self.assertEqual(self.entries(para(styled("Kept", '<w:rStyle w:val="Struck"/>')),
                                      styles=styles_part(char_style("Struck", STRIKE), defaults=STRIKE)), [])

    def test_note_references_fields_equations_and_deletions_record_nothing(self) -> None:
        reference = note_ref("1").replace("<w:r>", f"<w:r><w:rPr>{SUP}</w:rPr>")
        cited = complex_field(code(" ADDIN ZOTERO_ITEM CSL_CITATION {} "), styled("1", SUP))
        simple = f'<w:fldSimple w:instr=" NOTEREF n1 \\h "><w:r><w:rPr>{SUP}</w:rPr><w:t>2</w:t></w:r></w:fldSimple>'
        struck_deletion = deleted("Old clause.").replace("<w:r>", f"<w:r><w:rPr>{STRIKE}</w:rPr>")
        math = equation(f'<m:r><w:rPr>{SUP}</w:rPr><m:t>x</m:t></m:r>')
        body = para(run("Claim."), reference, cited, simple, struck_deletion, math)
        extra = {"word/footnotes.xml": notes_part(f'<w:footnote w:id="1"><w:p><w:r><w:rPr>{SUP}</w:rPr><w:footnoteRef/></w:r>'
                                                  f'{run(" A note.")}</w:p></w:footnote>'),
                 "word/endnotes.xml": notes_part(kind="endnote")}
        prose, meta = self.extract(body, extra=extra, relationships=NOTES_RELS)
        self.assertIn("Claim.[^footnote]12", prose)
        self.assertNotIn("formatting", meta)

    def test_moves_endnote_references_pictures_and_placeholders_record_nothing(self) -> None:
        moved_away = (f'<w:moveFrom w:id="6" w:author="Rev"><w:r><w:rPr>{STRIKE}</w:rPr>'
                      "<w:t>Moved away.</w:t></w:r></w:moveFrom>")
        endnote = note_ref("2", "endnote").replace("<w:r>", f"<w:r><w:rPr>{SUP}</w:rPr>")
        image = f"<w:r><w:rPr>{SUP}</w:rPr>{described_picture('img', 'Icon')}</w:r>"
        placeholder = f"<w:r><w:rPr>{SUP}</w:rPr><w:object/></w:r>"
        body = para(run("Text"), moved_away, endnote, image, placeholder)
        extra = {"word/footnotes.xml": notes_part(), "word/media/icon.png": "PNG",
                 "word/endnotes.xml": notes_part(f'<w:endnote w:id="2"><w:p>{run("End.")}</w:p></w:endnote>', kind="endnote")}
        prose, meta = self.extract(body, extra=extra, relationships=NOTES_RELS + image_rel("img", "media/icon.png"))
        self.assertIn("[Image", prose)
        self.assertNotIn("formatting", meta)

    def test_a_span_runs_on_across_a_note_reference_a_field_result_and_a_picture(self) -> None:
        reference = note_ref("1").replace("<w:r>", f"<w:r><w:rPr>{SUP}</w:rPr>")
        cited = complex_field(code(" REF terms \\h "), styled("Clause 4", STRIKE))
        image = f"<w:r><w:rPr>{STRIKE}</w:rPr>{described_picture('img', 'Logo')}</w:r>"
        body = para(styled("Struck one", STRIKE), reference, styled(" struck two, see ", STRIKE), cited,
                    styled(" for terms", STRIKE), image, styled(" and more.", STRIKE))
        extra = {"word/footnotes.xml": notes_part(f'<w:footnote w:id="1"><w:p>{run("A note.")}</w:p></w:footnote>'),
                 "word/endnotes.xml": notes_part(kind="endnote"), "word/media/logo.png": "PNG"}
        meta = self.extract(body, extra=extra, relationships=NOTES_RELS + image_rel("img", "media/logo.png"))[1]
        # Their text is left out, so a changed picture or field result is reported once, in its own section.
        self.assertEqual(meta["formatting"], [{"kind": "strikethrough", "text": "Struck one struck two, see for terms and more.",
                                               "part": "word/document.xml", "before": ""}])

    def test_ruby_is_read_base_first(self) -> None:
        ruby = (f'<w:r><w:ruby><w:rubyPr/><w:rt>{styled("kanji", SUP)}</w:rt>'
                f'<w:rubyBase>{styled("漢字", STRIKE)}</w:rubyBase></w:ruby></w:r>')
        prose, meta = self.extract(para(run("Read "), ruby, run(" aloud.")))
        self.assertEqual(prose, "Read 漢字(kanji) aloud.\n")
        self.assertEqual(meta["formatting"], [
            {"kind": "strikethrough", "text": "漢字", "part": "word/document.xml", "before": "Read"},
            {"kind": "superscript", "text": "kanji", "part": "word/document.xml", "before": "Read 漢字("},
        ])

    def test_a_missing_style_falls_back_to_the_default_style(self) -> None:
        styles = styles_part().replace('<w:name w:val="Normal"/>', f'<w:name w:val="Normal"/><w:rPr>{SUP}</w:rPr>')
        self.assertEqual(self.entries(para(styled("Up", '<w:rStyle w:val="Nope"/>'), style="Nope"), styles=styles),
                         [("superscript", "Up")])
        # The last style marked default for its type is the default.
        later = styles_part(char_style("Later", SUB, kind="paragraph").replace(
            'w:styleId="Later"', 'w:default="1" w:styleId="Later"'))
        self.assertEqual(self.entries(para(run("Down")), styles=later), [("subscript", "Down")])

    def test_tracked_insertions_are_recorded(self) -> None:
        body = para(run("E = mc"), f'<w:ins w:id="5" w:author="Rev">{styled("2", SUP)}</w:ins>')
        self.assertEqual(self.formatting(body), [{"kind": "superscript", "text": "2", "part": "word/document.xml",
                                                  "before": "E = mc"}])

    def test_unselected_alternate_content_records_nothing_twice(self) -> None:
        box = modern_text_box(para(styled("Boxed", STRIKE)))
        self.assertEqual(self.formatting(para(run("Anchor."), f"<w:r>{box}</w:r>")),
                         [{"kind": "strikethrough", "text": "Boxed", "part": "word/document.xml", "before": ""}])

    def test_parts_and_tables(self) -> None:
        footer = hf_part("ftr", para(styled("Draft only.", STRIKE)))
        footnotes = notes_part(f'<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r>{run(" See 10")}{styled("3", SUP)}'
                               "</w:p></w:footnote>")
        table = f"<w:tbl><w:tr><w:tc>{para(run('H'), styled('2', SUB), run('O'))}</w:tc></w:tr></w:tbl>"
        body = para(run("Body."), note_ref("1")) + table + sect_pr(("footer", "default", "footer1"))
        meta = self.extract(body, extra={"word/footer1.xml": footer, "word/footnotes.xml": footnotes,
                                         "word/endnotes.xml": notes_part(kind="endnote")},
                            relationships=NOTES_RELS + rel("footer1", "footer", "footer1.xml"))[1]
        self.assertEqual(meta["formatting"], [
            {"kind": "subscript", "text": "2", "part": "word/document.xml", "before": "H"},
            {"kind": "superscript", "text": "3", "part": "word/footnotes.xml", "before": "See 10"},
            {"kind": "strikethrough", "text": "Draft only.", "part": "footer", "before": ""},
        ])

    def test_the_coverage_warning_is_unchanged(self) -> None:
        _, meta = self.extract(PAIRS[0][2])
        self.assertIn("Formatting and page layout are not compared; unchanged prose is not an identical document.",
                      meta["warnings"])


class FormattingCliTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-formatting-cli-")
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.env = {**os.environ}
        self.env["PYTHONPATH"] = os.pathsep.join((str(PROJECT / "src"), self.env.get("PYTHONPATH", "")))

    def pilcrow(self, *args: str | Path, code: int = 0) -> str:
        result = subprocess.run([sys.executable, "-m", "pilcrow", *(str(arg) for arg in args)],
                                cwd=self.root, env=self.env, capture_output=True, timeout=60)
        self.assertEqual(result.returncode, code, f"args={args!r}\nstdout={result.stdout!r}\nstderr={result.stderr!r}")
        return result.stdout.decode("utf-8")

    def review(self, old: str, new: str, *, extra: dict[str, str] | None = None, relationships: str = "",
               code: int = 1) -> list[str]:
        """Review old -> new; return the formatting section's lines (empty when there is none)."""
        make_docx(self.root / "old.docx", old, extra=extra, relationships=relationships)
        make_docx(self.root / "new.docx", new, extra=extra, relationships=relationships)
        report = self.pilcrow("review", "old.docx", "new.docx", code=code)
        assert_same_report(self, report, self.pilcrow("review", "--format", "markdown", "old.docx", "new.docx", code=code))
        self.assertIn("Prose: no changes", report)
        block = next((b for b in report.split("\n\n") if b.startswith(TITLE + ":")), None)
        return [] if block is None else block.split("\n")[1:]

    def test_the_issue_pairs_make_check_stale_and_review_name_them(self) -> None:
        source = self.root / "doc.docx"
        prose = self.root / ".pilcrow" / "doc.docx.prose.md"
        for name, before, after, lines in PAIRS:
            with self.subTest(name):
                make_docx(source, before)
                self.pilcrow("export", source, "--root", self.root)
                prose_bytes = prose.read_bytes()
                make_docx(source, after)
                self.pilcrow("check", source, "--root", self.root, code=1)
                self.pilcrow("export", source, "--root", self.root)
                self.assertEqual(prose.read_bytes(), prose_bytes)
                self.pilcrow("check", source, "--root", self.root)
                self.assertEqual(self.review(before, after), lines)

    def test_review_wording(self) -> None:
        footer = rel("footer1", "footer", "footer1.xml")
        end = sect_pr(("footer", "default", "footer1"))
        self.assertEqual(self.review(para(run("Body.")) + end, para(run("Body.")) + end,
                                     extra={"word/footer1.xml": hf_part("ftr", para(styled("Draft only.", STRIKE)))},
                                     relationships=footer, code=0), [])
        make_docx(self.root / "old.docx", para(run("Body.")) + end,
                  extra={"word/footer1.xml": hf_part("ftr", para(run("Draft only.")))}, relationships=footer)
        make_docx(self.root / "new.docx", para(run("Body.")) + end,
                  extra={"word/footer1.xml": hf_part("ftr", para(styled("Draft only.", STRIKE)))}, relationships=footer)
        report = self.pilcrow("review", "old.docx", "new.docx", code=1)
        self.assertIn(f'{TITLE}:\n+ added strikethrough in footer: "Draft only."', report)

    def test_a_kind_change_is_one_line(self) -> None:
        old = para(run("The dose is 10"), styled("5", SUP), run(" units."))
        new = para(run("The dose is 10"), styled("5", SUB), run(" units."))
        self.assertEqual(self.review(old, new), ['~ "5" after "The dose is 10": superscript → subscript'])

    def test_an_edit_before_a_span_or_inside_it_is_one_line(self) -> None:
        old = para(run("The dose is 10"), styled("5", SUP), run(" units."))
        new = para(run("The dosage is 10"), styled("5", SUP), run(" units."))
        make_docx(self.root / "old.docx", old)
        make_docx(self.root / "new.docx", new)
        report = self.pilcrow("review", "old.docx", "new.docx", code=1)
        self.assertIn(f'{TITLE}:\n~ superscript: "5" after "The dose is 10" → "5" after "The dosage is 10"\n', report)
        old, new = para(styled(CLAUSE, STRIKE)), para(styled(CLAUSE.replace("monthly", "weekly"), STRIKE))
        make_docx(self.root / "old.docx", old)
        make_docx(self.root / "new.docx", new)
        report = self.pilcrow("review", "old.docx", "new.docx", code=1)
        self.assertIn(f'{TITLE}:\n~ strikethrough: "{CLAUSE}" → "{CLAUSE.replace("monthly", "weekly")}"\n', report)

    def test_a_footnote_entry_names_its_part(self) -> None:
        def footnotes(text: str) -> str:
            return notes_part(f'<w:footnote w:id="1"><w:p>{run("See 10")}{text}</w:p></w:footnote>')
        body = para(run("Body."), note_ref("1"))
        make_docx(self.root / "old.docx", body, extra={"word/footnotes.xml": footnotes(styled("3", SUP)),
                                                       "word/endnotes.xml": notes_part(kind="endnote")},
                  relationships=NOTES_RELS)
        make_docx(self.root / "new.docx", body, extra={"word/footnotes.xml": footnotes(run("3")),
                                                       "word/endnotes.xml": notes_part(kind="endnote")},
                  relationships=NOTES_RELS)
        report = self.pilcrow("review", "old.docx", "new.docx", code=1)
        self.assertIn(f'{TITLE}:\n- removed superscript in word/footnotes.xml: "3" after "See 10"\n', report)

    def test_the_section_follows_equations_and_symbols(self) -> None:
        old = para(run("x"), equation("a")) + para(run("The dose is 10"), styled("5", SUP))
        new = para(run("x"), equation("b")) + para(run("The dose is 105"))
        make_docx(self.root / "old.docx", old)
        make_docx(self.root / "new.docx", new)
        report = self.pilcrow("review", "old.docx", "new.docx", code=1)
        self.assertLess(report.index("Equations and symbols:"), report.index(TITLE + ":"))


class FormattingSummaryTests(unittest.TestCase):
    def setUp(self) -> None:
        if shutil.which("git") is None:
            self.skipTest("git is not installed")
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-formatting-summary-")
        self.addCleanup(self.temp.cleanup)
        base = Path(self.temp.name)
        self.repo = base / "repo"
        self.repo.mkdir()
        self.output = base / "summary.md"
        self.env = {**os.environ, "GIT_CEILING_DIRECTORIES": str(base)}
        patcher = patch.dict(os.environ, {"GIT_CEILING_DIRECTORIES": str(base)})
        patcher.start()
        self.addCleanup(patcher.stop)
        for args in (("init", "-q"), ("config", "user.name", "Pilcrow Test"),
                     ("config", "user.email", "pilcrow@example.invalid"), ("config", "commit.gpgsign", "false"),
                     ("config", "maintenance.auto", "false"), ("config", "gc.auto", "0")):
            self.git(*args)

    def git(self, *args: str) -> str:
        result = subprocess.run(["git", *args], cwd=self.repo, env=self.env, capture_output=True, timeout=60)
        self.assertEqual(result.returncode, 0, result.stderr)
        return result.stdout.decode("utf-8")

    def commit(self) -> str:
        self.git("add", "-A")
        self.git("commit", "-q", "--allow-empty", "-m", "commit")
        return self.git("rev-parse", "HEAD").strip()

    def summarize(self, base: str, mode: str) -> str:
        with redirect_stdout(io.StringIO()):
            self.assertEqual(summary.main([f"--base={base}", f"--root={self.repo}", f"--mode={mode}",
                                           f"--output={self.output}"]), 0)
        return self.output.read_text(encoding="utf-8")

    def test_outline_counts_the_section_without_text_and_full_shows_its_lines(self) -> None:
        make_docx(self.repo / "lease.docx", para(run(CLAUSE)))
        base = self.commit()
        make_docx(self.repo / "lease.docx", para(styled(CLAUSE, STRIKE)))
        self.commit()
        outline = self.summarize(base, "outline")
        self.assertIn(f"`lease.docx` — changed: {TITLE} (1)", outline)
        self.assertNotIn("tenant", outline)
        full = self.summarize(base, "full")
        self.assertIn(f"### {TITLE}", full)
        self.assertIn("added strikethrough", full)
        self.assertIn("tenant", full)


if __name__ == "__main__":
    unittest.main()
