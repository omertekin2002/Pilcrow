"""Sentence lines in exported prose for Chinese and Japanese, ellipses and French quotes (issue #122),
and Indic, Arabic, Urdu, Armenian, Ethiopic, Myanmar and Khmer terminators (issue #128),
and whole-word --word-diff marks for words with vowel signs (issue #130),
and footnote and endnote references after a sentence's full stop (issue #147),
and superscript citations after a sentence's full stop (issue #164).

Run with ``python -m unittest discover -s tests -v`` from the project root.
"""

from __future__ import annotations

import hashlib
import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

try:
    from .test_cli import (
        COMMENTS_REL,
        NOTES_RELS,
        NUMBERING_REL,
        PROJECT,
        abstract_num,
        code,
        comments_part,
        complex_field,
        end,
        hf_part,
        level,
        list_item,
        make_docx,
        modern_text_box,
        note_ref,
        noted_docx,
        notes_part,
        num,
        numbering,
        paragraph,
        rel,
        run,
        sect_pr,
        start,
    )
    from .test_formatting import STYLES_REL, SUP, char_style, para, styled, styles_part
    from .test_tables import cell, prose_of, row, table
except ImportError:  # discovered with -s tests: the directory itself is on sys.path
    from test_cli import (  # type: ignore[no-redef]
        COMMENTS_REL,
        NOTES_RELS,
        NUMBERING_REL,
        PROJECT,
        abstract_num,
        code,
        comments_part,
        complex_field,
        end,
        hf_part,
        level,
        list_item,
        make_docx,
        modern_text_box,
        note_ref,
        noted_docx,
        notes_part,
        num,
        numbering,
        paragraph,
        rel,
        run,
        sect_pr,
        start,
    )
    from test_formatting import STYLES_REL, SUP, char_style, para, styled, styles_part  # type: ignore[no-redef]
    from test_tables import cell, prose_of, row, table  # type: ignore[no-redef]

OLD_JAPANESE = "日本語の最初の文です。真ん中の文は短いです。最後の文もあります。"
NEW_JAPANESE = "日本語の最初の文です。真ん中の文は長いです。最後の文もあります。"
# Issue #147: note references after the full stop, as most academic and legal writing places them.
FOOTNOTED = ("Smith argued that markets clear.", " Jones disagreed.", " The debate continued for a decade.",
             ' "Nothing was settled."', " Later work (Lee 2001) reopened it.", " We follow Lee.")
FOOTNOTED_LINES = ("Smith argued that markets clear.[^{kind}]\nJones disagreed.[^{kind}]\n"
                   "The debate continued for a decade.[^{kind}]\n\"Nothing was settled.\"[^{kind}]\n"
                   "Later work (Lee 2001) reopened it.[^{kind}]\nWe follow Lee.\n")
# Issue #164: superscript citations after the full stop, as AMA, Vancouver, Nature and numeric
# Zotero and EndNote styles place them, as direct formatting and as a Zotero field's result.
CITED = (("Sentence number 0 reports a finding.", "1,2"), (" Sentence number 1 reports a finding.", "3–5"),
         (" Sentence number 2 reports a finding.", "6"))
ZOTERO = (("Zotero sentence 0 cites a source.", "1"), (" Zotero sentence 1 cites a source.", "2"),
          (" Zotero sentence 2 cites a source.", "3"))
CITED_LINES = ("Sentence number 0 reports a finding.1,2\nSentence number 1 reports a finding.3–5\n"
               "Sentence number 2 reports a finding.6\n\n"
               "Zotero sentence 0 cites a source.1\nZotero sentence 1 cites a source.2\n"
               "Zotero sentence 2 cites a source.3\n")
OLD_HINDI = "यह पहला वाक्य है। बीच का वाक्य छोटा है। यह अंतिम वाक्य है।"
NEW_HINDI = "यह पहला वाक्य है। बीच का वाक्य लंबा है। यह अंतिम वाक्य है।"


def changed_lines(diff: str) -> list[str]:
    """The removed and added lines of a unified diff, without its file headers."""
    return [line for line in diff.splitlines() if line[:1] in "-+" and not line.startswith(("---", "+++"))]


class CommandTests(unittest.TestCase):
    """Runs pilcrow and git in a temporary directory."""

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-sentences-")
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


class ReviewTests(CommandTests):
    def test_one_character_edit_is_one_changed_sentence(self) -> None:
        make_docx(self.root / "old.docx", paragraph(OLD_JAPANESE))
        make_docx(self.root / "new.docx", paragraph(NEW_JAPANESE))
        report = self.pilcrow("review", "old.docx", "new.docx", code=1)
        prose = next(block for block in report.split("\n\n") if block.startswith("Prose:"))
        self.assertEqual(changed_lines(prose), ["-真ん中の文は短いです。", "+真ん中の文は長いです。"])

    def test_word_diff_marks_the_changed_character(self) -> None:
        """Issue #126: --word-diff marks the one changed character, in both formats."""
        make_docx(self.root / "old.docx", paragraph(OLD_JAPANESE))
        make_docx(self.root / "new.docx", paragraph(NEW_JAPANESE))
        hunk = ("--- OLD\n+++ NEW\n@@ -1,3 +1,3 @@\n 日本語の最初の文です。\n"
                "~ 真ん中の文は[-短-]{+長+}いです。\n 最後の文もあります。\n")
        report = self.pilcrow("review", "--word-diff", "old.docx", "new.docx", code=1)
        prose = next(block for block in report.split("\n\n") if block.startswith("Prose:"))
        self.assertEqual(prose + "\n", "Prose:\n" + hunk)
        markdown = self.pilcrow("review", "--format", "markdown", "--word-diff", "old.docx", "new.docx", code=1)
        self.assertIn("### Prose\n\n```diff\n" + hunk + "```\n", markdown)

    def test_git_diff_of_the_exported_prose(self) -> None:
        make_docx(self.root / "old.docx", paragraph(OLD_JAPANESE))
        make_docx(self.root / "new.docx", paragraph(NEW_JAPANESE))
        self.pilcrow("export", "old.docx", "new.docx")
        old, new = (self.root / ".pilcrow" / f"{name}.docx.prose.md" for name in ("old", "new"))
        self.assertEqual(old.read_text(encoding="utf-8"),
                         "日本語の最初の文です。\n真ん中の文は短いです。\n最後の文もあります。\n")
        diff = self.run_tool("git", "diff", "--no-index", "--no-color", "--", str(old), str(new), code=1)
        self.assertEqual(changed_lines(diff), ["-真ん中の文は短いです。", "+真ん中の文は長いです。"])

    def test_one_word_hindi_edit_is_one_changed_sentence(self) -> None:
        """Issue #128: a sentence ends at the danda, so review shows only the middle sentence."""
        make_docx(self.root / "old.docx", paragraph(OLD_HINDI))
        make_docx(self.root / "new.docx", paragraph(NEW_HINDI))
        report = self.pilcrow("review", "old.docx", "new.docx", code=1)
        prose = next(block for block in report.split("\n\n") if block.startswith("Prose:"))
        self.assertEqual(changed_lines(prose), ["-बीच का वाक्य छोटा है।", "+बीच का वाक्य लंबा है।"])

    def test_word_diff_marks_whole_hindi_words(self) -> None:
        """Issue #130: vowel signs stay inside their word, so --word-diff marks the whole changed word."""
        make_docx(self.root / "old.docx", paragraph(OLD_HINDI))
        make_docx(self.root / "new.docx", paragraph(NEW_HINDI))
        hunk = ("--- OLD\n+++ NEW\n@@ -1,3 +1,3 @@\n यह पहला वाक्य है।\n"
                "~ बीच का वाक्य [-छोटा-]{+लंबा+} है।\n यह अंतिम वाक्य है।\n")
        report = self.pilcrow("review", "--word-diff", "old.docx", "new.docx", code=1)
        prose = next(block for block in report.split("\n\n") if block.startswith("Prose:"))
        self.assertEqual(prose + "\n", "Prose:\n" + hunk)
        markdown = self.pilcrow("review", "--format", "markdown", "--word-diff", "old.docx", "new.docx", code=1)
        self.assertIn("### Prose\n\n```diff\n" + hunk + "```\n", markdown)

    def test_git_diff_of_the_exported_hindi_prose(self) -> None:
        make_docx(self.root / "old.docx", paragraph(OLD_HINDI))
        make_docx(self.root / "new.docx", paragraph(NEW_HINDI))
        self.pilcrow("export", "old.docx", "new.docx")
        old, new = (self.root / ".pilcrow" / f"{name}.docx.prose.md" for name in ("old", "new"))
        self.assertEqual(old.read_text(encoding="utf-8"),
                         "यह पहला वाक्य है।\nबीच का वाक्य छोटा है।\nयह अंतिम वाक्य है।\n")
        diff = self.run_tool("git", "diff", "--no-index", "--no-color", "--", str(old), str(new), code=1)
        self.assertEqual(changed_lines(diff), ["-बीच का वाक्य छोटा है।", "+बीच का वाक्य लंबा है।"])


class NoteReferenceTests(CommandTests):
    """Issue #147: a paragraph with a note reference after each full stop has one line per sentence."""

    def footnoted(self, name: str, kind: str, middle: str = "Jones disagreed.") -> None:
        texts = [text.replace("Jones disagreed.", middle) for text in FOOTNOTED]
        runs = "".join(run(text) + (note_ref(str(n + 1), kind) if n < 5 else "") for n, text in enumerate(texts))
        notes = [(str(n), f"Source {n}.") for n in range(1, 6)]
        if kind == "footnote":
            noted_docx(self.root / name, f"<w:p>{runs}</w:p>", notes)
        else:
            noted_docx(self.root / name, f"<w:p>{runs}</w:p>", [], notes)

    def test_each_footnoted_sentence_is_a_line(self) -> None:
        for kind in ("footnote", "endnote"):
            with self.subTest(kind=kind):
                self.footnoted(f"{kind}.docx", kind)
                prose = self.pilcrow("textconv", f"{kind}.docx")
                label = kind.capitalize()
                notes = "".join(f"[{label}]\n\nSource {n}.\n\n[/{label}]\n\n" for n in range(1, 6))
                self.assertEqual(prose, FOOTNOTED_LINES.format(kind=kind) + "\n" + notes.rstrip("\n") + "\n")

    def test_a_one_word_edit_is_one_changed_sentence(self) -> None:
        for kind in ("footnote", "endnote"):
            with self.subTest(kind=kind):
                self.footnoted(f"old-{kind}.docx", kind)
                self.footnoted(f"new-{kind}.docx", kind, "Jones strongly disagreed.")
                report = self.pilcrow("review", "--word-diff", f"old-{kind}.docx", f"new-{kind}.docx", code=1)
                prose = next(block for block in report.split("\n\n") if block.startswith("Prose:"))
                changed = [line for line in prose.splitlines()[3:] if line[:1] in "-+~"]
                self.assertEqual(changed, [f"~ Jones {{+strongly +}}disagreed.[^{kind}]"])
                report = self.pilcrow("review", f"old-{kind}.docx", f"new-{kind}.docx", code=1)
                prose = next(block for block in report.split("\n\n") if block.startswith("Prose:"))
                self.assertEqual(changed_lines(prose), [f"-Jones disagreed.[^{kind}]",
                                                        f"+Jones strongly disagreed.[^{kind}]"])


def zotero(number: str) -> str:
    """A Zotero citation field whose result is the superscript ``number``."""
    return complex_field(code(' ADDIN ZOTERO_ITEM CSL_CITATION {"citationID":"a1"} '), styled(number, SUP))


def cited_body(verb: str = "reports") -> str:
    """The issue's two paragraphs: direct superscript runs, then superscript Zotero field results."""
    direct = para(*(run(text.replace("reports", verb)) + styled(number, SUP) for text, number in CITED))
    fields = para(*(run(text) + zotero(number) for text, number in ZOTERO))
    return direct + fields


def cited(text: str, number: str, properties: str = SUP) -> str:
    """A paragraph: ``text``, the superscript ``number``, then " Next sentence." """
    return para(run(text), styled(number, properties), run(" Next sentence."))


CITED_STYLES = styles_part(char_style("Cite", SUP), char_style("CiteBased", "<w:b/>", based_on="Cite"),
                           char_style("CitePara", SUP, kind="paragraph"))


class CitationTests(CommandTests):
    """Issue #164: a superscript citation after a full stop stays with its sentence, which ends after it."""

    def extract(self, body: str, *, styles: str | None = None, extra: dict[str, str] | None = None,
                relationships: str = "", name: str = "doc.docx") -> tuple[str, dict[str, bytes]]:
        from pilcrow.extract import extract

        parts = dict(extra or {})
        if styles is not None:
            parts["word/styles.xml"] = styles
            relationships += STYLES_REL
        path = self.root / name
        make_docx(path, body, extra=parts, relationships=relationships)
        result = extract(path)
        outputs = result.outputs()
        for name_, data in outputs.items():
            self.assertNotIn(b"\x03", data, name_)
            self.assertNotIn(b"\x04", data, name_)
        return result.prose, outputs

    def prose(self, body: str, **kwargs: object) -> str:
        return self.extract(body, **kwargs)[0]  # type: ignore[arg-type]

    def test_the_issue_paragraphs_are_six_sentence_lines(self) -> None:
        make_docx(self.root / "cited.docx", cited_body())
        self.assertEqual(self.pilcrow("textconv", "cited.docx"), CITED_LINES)
        self.pilcrow("export", "cited.docx")
        self.assertEqual((self.root / ".pilcrow" / "cited.docx.prose.md").read_text(encoding="utf-8"), CITED_LINES)

    def test_a_one_word_edit_is_one_changed_sentence(self) -> None:
        body = paragraph("Introduction.") + cited_body() + paragraph("Methods.") + paragraph("Results.")
        make_docx(self.root / "old.docx", paragraph("Introduction.") + cited_body() + paragraph("Methods.")
                  + paragraph("Results."))
        make_docx(self.root / "new.docx", body.replace("Sentence number 1 reports", "Sentence number 1 claims"))
        report = self.pilcrow("review", "old.docx", "new.docx", code=1)
        prose = next(block for block in report.split("\n\n") if block.startswith("Prose:"))
        self.assertEqual(changed_lines(prose), ["-Sentence number 1 reports a finding.3–5",
                                                "+Sentence number 1 claims a finding.3–5"])
        report = self.pilcrow("review", "--word-diff", "old.docx", "new.docx", code=1)
        prose = next(block for block in report.split("\n\n") if block.startswith("Prose:"))
        changed = [line for line in prose.splitlines()[3:] if line[:1] in "-+~"]
        self.assertEqual(changed, ["~ Sentence number 1 [-reports-]{+claims+} a finding.3–5"])
        self.pilcrow("export", "old.docx", "new.docx")
        old, new = (self.root / ".pilcrow" / f"{name}.docx.prose.md" for name in ("old", "new"))
        diff = self.run_tool("git", "diff", "--no-index", "--no-color", "--", str(old), str(new), code=1)
        self.assertEqual(changed_lines(diff), ["-Sentence number 1 reports a finding.3–5",
                                               "+Sentence number 1 claims a finding.3–5"])

    def test_superscript_from_styles_splits_like_direct_formatting(self) -> None:
        split = "A finding.4\nNext sentence.\n"
        cases = {
            "direct": (cited("A finding.", "4"), split),
            "character style": (cited("A finding.", "4", '<w:rStyle w:val="Cite"/>'), split),
            "based-on character style": (cited("A finding.", "4", '<w:rStyle w:val="CiteBased"/>'), split),
            "paragraph style": (para(styled("A finding.", '<w:vertAlign w:val="baseline"/>'), run("4"),
                                     styled(" Next sentence.", '<w:vertAlign w:val="baseline"/>'), style="CitePara"),
                                split),
            "baseline over a superscript character style": (
                cited("A finding.", "4", '<w:rStyle w:val="Cite"/><w:vertAlign w:val="baseline"/>'),
                "A finding.4 Next sentence.\n"),
            "subscript": (cited("A finding.", "4", '<w:vertAlign w:val="subscript"/>'), "A finding.4 Next sentence.\n"),
            "raised position": (cited("A finding.", "4", '<w:position w:val="6"/>'), "A finding.4 Next sentence.\n"),
        }
        for name, (body, expected) in cases.items():
            with self.subTest(name):
                self.assertEqual(self.prose(body, styles=CITED_STYLES), expected)

    def test_a_citation_split_into_runs_reads_as_one(self) -> None:
        # Word may store one citation in several runs, whitespace runs included; each splits as one run does.
        for citation in ("1, 2", "1,2", "3–5", "1, 4–6", "* †"):
            with self.subTest(citation):
                expected = self.prose(cited("A finding.", citation), name="whole.docx")
                self.assertEqual(expected, f"A finding.{citation}\nNext sentence.\n")
                pieces = "".join(styled(char, SUP) for char in citation)
                self.assertEqual(self.prose(para(run("A finding."), pieces, run(" Next sentence."))), expected)
                trailing = para(run("A finding."), styled(citation, SUP), styled(" ", SUP), run("Next sentence."))
                self.assertEqual(self.prose(trailing, name="trailing.docx"), expected)

    def test_tabs_symbols_and_non_breaking_hyphens_belong_to_the_citation(self) -> None:
        raised = f"<w:rPr>{SUP}</w:rPr>"
        cases = {
            "tab": (f"<w:r>{raised}<w:t>1,</w:t><w:tab/><w:t>2</w:t></w:r>", "A finding.1, 2\nNext sentence.\n"),
            "non-breaking hyphen": (f"<w:r>{raised}<w:t>1</w:t><w:noBreakHyphen/><w:t>3</w:t></w:r>",
                                    "A finding.1\u20113\nNext sentence.\n"),
            "symbol": (f'<w:r>{raised}<w:sym w:font="Symbol" w:char="F032"/></w:r>', "A finding.2\nNext sentence.\n"),
        }
        for name, (runs, expected) in cases.items():
            with self.subTest(name):
                self.assertEqual(self.prose(para(run("A finding."), runs, run(" Next sentence."))), expected)

    def test_whitespace_in_superscript_reads_as_before(self) -> None:
        # A whitespace-only superscript run changes nothing where no citation follows a stop.
        cases = (para(run("A"), styled(" ", SUP), run("B. Next.")),
                 para(run("A finding."), styled(" ", SUP), styled("4", SUP), run(" Next sentence.")),
                 para(run("Read "), '<w:r><w:ruby><w:rubyPr/><w:rt>' + styled(" ", SUP) + "</w:rt><w:rubyBase>"
                      + run("漢字") + "</w:rubyBase></w:ruby></w:r>", run(" aloud.")))
        for body in cases:
            with self.subTest(body):
                bare = body.replace(f"<w:rPr>{SUP}</w:rPr>", "")
                self.assertEqual(self.prose(body), self.prose(bare, name="bare.docx"))

    def test_doc_defaults_make_every_run_superscript(self) -> None:
        # The whole paragraph is one superscript span, which is no citation.
        self.assertEqual(self.prose(cited("A finding.", "4", ""), styles=styles_part(defaults=SUP)),
                         "A finding.4 Next sentence.\n")

    def test_after_a_full_width_terminator_no_whitespace_is_needed(self) -> None:
        self.assertEqual(self.prose(para(run("本当。"), styled("1", SUP), run("次の文。"))), "本当。1\n次の文。\n")
        self.assertEqual(self.prose(para(run("「本当？」"), styled("1", SUP), run("と言った。"))), "「本当？」1と言った。\n")

    def test_french_spacing_and_full_width_digits(self) -> None:
        cases = {
            "spaced closing guillemet": (para(run("« Les résultats sont probants. »"), styled("12", SUP),
                                              run(" Une autre étude.")),
                                         "« Les résultats sont probants. »12\nUne autre étude.\n"),
            "nonbreaking space before the guillemet": (para(run("« Probants.\u00a0»"), styled("3", SUP), run(" Puis.")),
                                                       "« Probants. »3\nPuis.\n"),
            "full-width digit": (para(run("検証した。"), styled("１", SUP), run("次の試験を行った。")),
                                 "検証した。１\n次の試験を行った。\n"),
        }
        for name, (body, expected) in cases.items():
            with self.subTest(name):
                self.assertEqual(self.prose(body), expected)

    def test_superscripts_that_are_not_citations_read_as_before(self) -> None:
        cases = {
            "letters after a full stop": (para(run("Acme."), styled("TM", SUP), run(" Next sentence.")),
                                          "Acme.TM Next sentence.\n"),
            "an ordinal": (para(run("The 1"), styled("st", SUP), run(" one. Next sentence.")),
                           "The 1st one.\nNext sentence.\n"),
            "after whitespace": (para(run("A finding. "), styled("4", SUP), run(" Next one.")),
                                 "A finding.\n4 Next one.\n"),
            "before the full stop": (para(run("An effect"), styled("4", SUP), run(". Next sentence.")),
                                     "An effect4.\nNext sentence.\n"),
            "a power of ten": (para(run("A dose of 10"), styled("5", SUP), run(" units. Next sentence.")),
                               "A dose of 105 units.\nNext sentence.\n"),
            "a bracketed number": (para(run("A finding."), styled("[4]", SUP), run(" Next sentence.")),
                                   "A finding.[4] Next sentence.\n"),
            "an opening guillemet": (para(run("Der Bericht endet. »"), styled("14", SUP), run("C wurde gemessen.«")),
                                     "Der Bericht endet.\n»14C wurde gemessen.«\n"),
            "an opening guillemet before a hyphen": (
                para(run("Der Bericht endet. »"), styled("14", SUP), run("-C wurde gemessen.«")),
                "Der Bericht endet.\n»14-C wurde gemessen.«\n"),
            "a closer with no terminator": (para(run("See (Smith)"), styled("4", SUP), run(" Next sentence.")),
                                            "See (Smith)4 Next sentence.\n"),
            "a full-width decimal point": (para(run("価格は３．"), styled("50", SUP), run("ドルです。")),
                                           "価格は３．50ドルです。\n"),
            "an equation's superscript": (para(run("Energy."), '<m:oMath xmlns:m="http://schemas.openxmlformats.org/'
                                               'officeDocument/2006/math"><m:sSup><m:e><m:r><m:t>c</m:t></m:r></m:e>'
                                               '<m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath>',
                                               run(" Next sentence.")), None),
        }
        for name, (body, expected) in cases.items():
            with self.subTest(name):
                bare = body.replace(f"<w:rPr>{SUP}</w:rPr>", "")
                found = self.prose(body)
                self.assertEqual(found, self.prose(bare, name="bare.docx"))
                if expected is not None:
                    self.assertEqual(found, expected)

    def test_abbreviation_and_lowercase_rules_still_look_at_the_stop(self) -> None:
        cases = {
            "et al. then lowercase": (para(run("Smith et al."), styled("5", SUP), run(" reported it.")),
                                      "Smith et al.5 reported it.\n"),
            "et al. then a capital": (para(run("As shown by et al."), styled("5", SUP), run(" Then more.")),
                                      "As shown by et al.5 Then more.\n"),
            "lowercase": (para(run("A finding."), styled("5", SUP), run(" and more.")), "A finding.5 and more.\n"),
            "a typed paragraph number": (para(run("1."), styled("2", SUP), run(" Scope of work.")),
                                         "1.2 Scope of work.\n"),
            "after a closing quote": (para(run('He said "stop."'), styled("2", SUP), run(" Then left.")),
                                      'He said "stop."2\nThen left.\n'),
            "with a footnote reference": (para(run("A finding."), styled("2", SUP), note_ref("1"),
                                               run(" Next sentence.")), None),
        }
        notes = {"word/footnotes.xml": notes_part('<w:footnote w:id="1"><w:p><w:r><w:t>Note.</w:t></w:r></w:p></w:footnote>'),
                 "word/endnotes.xml": notes_part(kind="endnote")}
        for name, (body, expected) in cases.items():
            with self.subTest(name):
                found = (self.prose(body) if expected is not None
                         else self.prose(body, extra=notes, relationships=NOTES_RELS))
                if expected is None:
                    self.assertTrue(found.startswith("A finding.2[^footnote]\nNext sentence.\n"), found)
                else:
                    self.assertEqual(found, expected)

    def test_citations_split_in_every_story(self) -> None:
        sentence = para(run("A finding."), styled("1", SUP), run(" Next sentence."))
        footnotes = notes_part(f'<w:footnote w:id="1"><w:p>{run("Noted.")}{styled("2", SUP)}{run(" Then.")}</w:p></w:footnote>')
        endnotes = notes_part(f'<w:endnote w:id="2"><w:p>{run("Ended.")}{styled("3", SUP)}{run(" Then.")}</w:p></w:endnote>',
                              kind="endnote")
        header = hf_part("hdr", para(run("Header text."), styled("4", SUP), run(" Then.")))
        table_xml = table(row("Head", "Note"), row("Plain", cell(text="x")))
        table_xml = table_xml.replace(run("x"), run("Cell text.") + styled("5", SUP) + run(" Then."))
        box = modern_text_box(para(run("Boxed text."), styled("6", SUP), run(" Then.")))
        noteref = (f'<w:fldSimple w:instr=" NOTEREF n1 \\f \\h "><w:r><w:rPr>{SUP}</w:rPr><w:t>7</w:t></w:r>'
                   "</w:fldSimple>")
        endnote_cite = complex_field(code(" ADDIN EN.CITE <EndNote/> "), styled("8", SUP))
        body = (sentence + para(run("Body."), note_ref("1"), run(" More."), note_ref("2", "endnote"))
                + table_xml + para(run("Anchor."), f"<w:r>{box}</w:r>")
                + para(run("Simple field."), noteref, run(" Then."))
                + para(run("EndNote field."), endnote_cite, run(" Then."))
                + sect_pr(("header", "default", "header1")))
        prose = self.prose(body, extra={"word/footnotes.xml": footnotes, "word/endnotes.xml": endnotes,
                                        "word/header1.xml": header},
                           relationships=NOTES_RELS + rel("header1", "header", "header1.xml"))
        for expected in ("A finding.1\nNext sentence.", "Noted.2\nThen.", "Ended.3\nThen.", "Header text.4\nThen.",
                         "Cell text.5\nThen.", "Boxed text.6\nThen.", "Simple field.7\nThen.", "EndNote field.8\nThen."):
            with self.subTest(expected):
                self.assertIn(expected, prose)

    def test_no_marks_reach_anchors_links_or_formatting(self) -> None:
        link = rel("link", "hyperlink", "https://example.invalid/", external=True)
        body = (para(run("A finding."), start("0"), styled("1,2", SUP), run(" Next"), end("0"), run(" sentence."))
                + para(run("See "), f'<w:hyperlink r:id="link">{run("a source.")}{styled("3", SUP)}</w:hyperlink>',
                       run(" Next sentence.")))
        prose, outputs = self.extract(body, extra={"word/comments.xml": comments_part({"0": "Check."})},
                                      relationships=COMMENTS_REL + link)
        self.assertEqual(prose, "A finding.1,2\nNext sentence.\n\nSee a source.3\nNext sentence.\n")
        meta = json.loads(outputs[".meta.json"])
        self.assertEqual([entry["anchor"] for entry in meta["review"] if entry["kind"] == "comment"], ["1,2 Next"])
        self.assertEqual([entry["text"] for entry in meta["hyperlinks"]], ["a source.3"])
        self.assertEqual([(entry["text"], entry["before"]) for entry in meta["formatting"]],
                         [("1,2", "A finding."), ("3", "See a source.")])

    def test_a_document_with_superscripts_elsewhere_matches_v0_1_15(self) -> None:
        # Hashes of the companions v0.1.15 (d70d9a8) writes for this document: no superscript
        # citation sits right after a terminator, so nothing changes.
        body = (para(run("A dose of 10"), styled("5", SUP), run(" units. Water is H"), styled("2", '<w:vertAlign w:val="subscript"/>'),
                     run("O. Acme."), styled("TM", SUP), run(" Next. The 1"), styled("st", SUP), run(" one."))
                + para(run("An effect"), styled("4", SUP), run(". Cited. "), styled("5", SUP), run(" Next."))
                + para(run("Claim."), zotero("[6]"), run(" Next. Then"), zotero("7"), run(" here.")))
        _, outputs = self.extract(mixed_body() + body, styles=CITED_STYLES,
                                  extra={"word/numbering.xml": numbering(abstract_num("0", level()), num("1", "0"))},
                                  relationships=NUMBERING_REL)
        self.assertEqual({key: hashlib.sha256(data).hexdigest() for key, data in outputs.items()}, SUPERSCRIPTS_V0_1_15)


class TableTests(unittest.TestCase):
    """A cell now split into two sentence lines leaves the `| … |` row form for the block form."""

    def prose(self, text: str) -> str:
        return prose_of(table(row("Head", "Note"), row("Plain", cell(text=text)), row("Tail", "End")))

    def test_a_cell_with_two_japanese_sentences_is_a_block(self) -> None:
        self.assertEqual(self.prose("はい。いいえ。"),
                         "[Table]\n\n| Head | Note |\n\n[Row]\n\n[Cell]\n\nPlain\n\n[Cell]\n\n"
                         "はい。\nいいえ。\n\n[/Row]\n\n| Tail | End |\n\n[/Table]\n")

    def test_a_cell_with_a_french_quotation_and_a_sentence_is_a_block(self) -> None:
        self.assertEqual(self.prose("« Oui. » Non."),
                         "[Table]\n\n| Head | Note |\n\n[Row]\n\n[Cell]\n\nPlain\n\n[Cell]\n\n"
                         "« Oui. »\nNon.\n\n[/Row]\n\n| Tail | End |\n\n[/Table]\n")

    def test_a_cell_with_one_quoted_japanese_sentence_stays_a_row(self) -> None:
        self.assertEqual(self.prose("「こんにちは。」と言った。"),
                         "[Table]\n\n| Head | Note |\n| Plain | 「こんにちは。」と言った。 |\n| Tail | End |\n\n[/Table]\n")


def mixed_body() -> str:
    """Japanese, Chinese, French, German and English text with none of 。！？…»›, and "．" only before a digit."""
    return (paragraph("Results", '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>')
            + paragraph("Dr. Kaya measured 3.14 units. The control was unchanged.")
            + paragraph("日本語の文、読点だけ「引用」と（注）です")
            + paragraph("中文句子，没有句号 3.5 和 ３．５ 都在")
            + paragraph("Il a dit « Bonjour, puis ‹ salut. Puis il est parti.")
            + paragraph("Er sagte „Hallo.“ Dann ging er.")
            + paragraph('Wait... Really? Yes! He said "Stop." Then he left.')
            + list_item("Review the result.", "1") + list_item("Then the next.", "1", 1)
            + table(row("Item", "「数量」"), row("Total", "Two. Lines.")))


# Issue #128: the terminators it adds. A document without them exports as v0.1.12 did.
NEW_IN_128 = "\u0964\u0965\u061f\u06d4\u0589\u1362\u1367\u104b\u17d4"


def scripts_body() -> str:
    """Hindi, Bengali, Arabic, Urdu, Armenian, Amharic, Burmese, Khmer, Tibetan and Greek text
    with none of issue #128's terminators: commas, Latin full stops, and marks it leaves out."""
    return (paragraph("भाषाएँ", '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>')
            + paragraph("यह वाक्य, बिना दंड के, जारी रहता है. डॉ. शर्मा ने कहा")
            + paragraph("এটি একটি বাক্য, দাঁড়ি ছাড়া")
            + paragraph("هذه الجملة الأولى. وهذه، بفاصلة، الثانية!")
            + paragraph("یہ جملہ، بغیر ختمہ کے")
            + paragraph("Սա նախադասություն է, առանց վերջակետի")
            + paragraph("ይህ ዓረፍተ ነገር ነው፣ ያለ ነጥብ")
            + paragraph("ဒါက ဝါကျ ဖြစ်တယ်၊ ပုဒ်မ မပါ")
            + paragraph("ខ្ញុំទៅផ្សារ ៕ គាត់នៅផ្ទះ")
            + paragraph("བོད་ཡིག། ཡི་གེ།")
            + paragraph("Τι είναι; Ένα βιβλίο. Το διάβασα.")
            + list_item("नियम पढ़ें.", "1")
            + table(row("भाषा", "مثال"), row("Two. Lines.", "एक, दो")))


class UpgradeTests(unittest.TestCase):
    def test_documents_without_the_new_characters_match_v0_1_12(self) -> None:
        # Hashes of the companions `uvx --from pilcrow-docx==0.1.12 pilcrow export` writes for this document.
        from pilcrow.extract import extract

        parts = {"word/numbering.xml": numbering(abstract_num("0", level()), num("1", "0"))}
        with tempfile.TemporaryDirectory(prefix="pilcrow-sentences-") as temp:
            path = Path(temp) / "mixed.docx"
            make_docx(path, mixed_body(), extra=parts, relationships=NUMBERING_REL)
            result = extract(path)
        # Only "３．５" holds a full-width full stop, as a decimal point, which never ends a sentence.
        self.assertFalse(set("。！？…»›").intersection(result.prose))
        self.assertEqual(result.prose.count("．"), 1)
        outputs = {key: hashlib.sha256(data).hexdigest() for key, data in result.outputs().items()}
        self.assertEqual(outputs, MIXED_V0_1_12)

    def test_documents_without_128_terminators_match_v0_1_12(self) -> None:
        # Hashes of the companions `uvx --from pilcrow-docx==0.1.12 pilcrow export` writes for this document.
        from pilcrow.extract import extract

        parts = {"word/numbering.xml": numbering(abstract_num("0", level()), num("1", "0"))}
        with tempfile.TemporaryDirectory(prefix="pilcrow-sentences-") as temp:
            path = Path(temp) / "scripts.docx"
            make_docx(path, scripts_body(), extra=parts, relationships=NUMBERING_REL)
            result = extract(path)
        self.assertFalse(set(NEW_IN_128).intersection(result.prose))
        outputs = {key: hashlib.sha256(data).hexdigest() for key, data in result.outputs().items()}
        self.assertEqual(outputs, SCRIPTS_V0_1_12)


# Recorded from v0.1.12 from PyPI; see test_documents_without_the_new_characters_match_v0_1_12.
MIXED_V0_1_12 = {
    ".prose.md": "3c50f4bfaf4a36f64b56064fcd1682d8b6832e50436606f24ad5b69933de8be6",
    ".meta.json": "1a665302c601118dd53dcc39e9ecf3e3d8dccfea285cf2db65b77c417d52ea3d",
}
# Recorded from v0.1.12 from PyPI; see test_documents_without_128_terminators_match_v0_1_12.
SCRIPTS_V0_1_12 = {
    ".prose.md": "682ca4e12494f4088a4ee1bf85296bba1537f7f60f3a3f0c0ea6a8e0ea7dbe3f",
    ".meta.json": "d437119570dd9999c6c1108d3eec26d1b00e8843e343ea58d7e40210b98982f3",
}

# Recorded from v0.1.15 (d70d9a8); see test_a_document_with_superscripts_elsewhere_matches_v0_1_15.
SUPERSCRIPTS_V0_1_15 = {
    ".prose.md": "3e92417be4007009d6697a39eb5bb8ace0f394e20b9219aad5636409e6aae603",
    ".meta.json": "87ee4e6da740d527664db690f85a91fe6d7c62bc6a7dbe08814f196f9e2f23df",
}


if __name__ == "__main__":
    unittest.main()
