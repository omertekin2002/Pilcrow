"""Sentence lines in exported prose for Chinese and Japanese, ellipses and French quotes (issue #122),
and Indic, Arabic, Urdu, Armenian, Ethiopic, Myanmar and Khmer terminators (issue #128),
and whole-word --word-diff marks for words with vowel signs (issue #130),
and footnote and endnote references after a sentence's full stop (issue #147).

Run with ``python -m unittest discover -s tests -v`` from the project root.
"""

from __future__ import annotations

import hashlib
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

try:
    from .test_cli import (
        NUMBERING_REL,
        PROJECT,
        abstract_num,
        level,
        list_item,
        make_docx,
        note_ref,
        noted_docx,
        num,
        numbering,
        paragraph,
        run,
    )
    from .test_tables import cell, prose_of, row, table
except ImportError:  # discovered with -s tests: the directory itself is on sys.path
    from test_cli import (  # type: ignore[no-redef]
        NUMBERING_REL,
        PROJECT,
        abstract_num,
        level,
        list_item,
        make_docx,
        note_ref,
        noted_docx,
        num,
        numbering,
        paragraph,
        run,
    )
    from test_tables import cell, prose_of, row, table  # type: ignore[no-redef]

OLD_JAPANESE = "日本語の最初の文です。真ん中の文は短いです。最後の文もあります。"
NEW_JAPANESE = "日本語の最初の文です。真ん中の文は長いです。最後の文もあります。"
# Issue #147: note references after the full stop, as most academic and legal writing places them.
FOOTNOTED = ("Smith argued that markets clear.", " Jones disagreed.", " The debate continued for a decade.",
             ' "Nothing was settled."', " Later work (Lee 2001) reopened it.", " We follow Lee.")
FOOTNOTED_LINES = ("Smith argued that markets clear.[^{kind}]\nJones disagreed.[^{kind}]\n"
                   "The debate continued for a decade.[^{kind}]\n\"Nothing was settled.\"[^{kind}]\n"
                   "Later work (Lee 2001) reopened it.[^{kind}]\nWe follow Lee.\n")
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


if __name__ == "__main__":
    unittest.main()
