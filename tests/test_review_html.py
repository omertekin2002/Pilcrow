"""`pilcrow review --format html`: one self-contained, inert HTML page per review.

Run with ``python -m unittest discover -s tests -v`` from the project root.
"""

from __future__ import annotations

import html
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from html.parser import HTMLParser
from pathlib import Path

from pilcrow.htmlreport import marked

try:
    from .test_cli import (
        COMMENTS_REL,
        PROJECT,
        R,
        comments_part,
        described_picture,
        end,
        image_rel,
        make_docx,
        paragraph,
        run,
        start,
    )
    from .test_review_all import CLAUSES
except ImportError:  # discovered with -s tests: the directory itself is on sys.path
    from test_cli import (  # type: ignore[no-redef]
        COMMENTS_REL,
        PROJECT,
        R,
        comments_part,
        described_picture,
        end,
        image_rel,
        make_docx,
        paragraph,
        run,
        start,
    )
    from test_review_all import CLAUSES  # type: ignore[no-redef]

CSP = "<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; style-src 'unsafe-inline'\">"
VOID = {"meta", "br", "hr", "img", "input", "link", "wbr"}
BLOCKS = {"h2", "h3", "p", "li", "pre", "ul", "section"}
HOSTILE = '<script>alert(1)</script> "><img src=x onerror=alert(2)> &amp; [-x-] {+y+}'
MOVED = ["Clause one moves.", "Clause two moves too.", "Clause three moves along."]
STAY = ["Alpha stays here.", "Beta stays here.", "Gamma stays here.", "Delta stays here.", "Epsilon stays here."]


class Page(HTMLParser):
    """Checks that tags balance and collects the page's visible text, one line per block or ``<pre>`` line."""

    def __init__(self, test: unittest.TestCase) -> None:
        super().__init__(convert_charrefs=True)
        self.test = test
        self.stack: list[str] = []
        self.tags: list[tuple[str, list[tuple[str, str | None]]]] = []
        self.text: list[str] = []
        self.hidden = 0  # inside <head>

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        self.tags.append((tag, attrs))
        if tag in BLOCKS:
            self.text.append("\n")
        if tag == "head":
            self.hidden += 1
        if tag not in VOID:
            self.stack.append(tag)

    def handle_startendtag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        self.test.fail(f"self-closing <{tag}/>")

    def handle_endtag(self, tag: str) -> None:
        self.test.assertTrue(self.stack, f"</{tag}> closes nothing")
        self.test.assertEqual(self.stack.pop(), tag)
        if tag == "head":
            self.hidden -= 1
        if tag in BLOCKS:
            self.text.append("\n")

    def handle_data(self, data: str) -> None:
        if not self.hidden:
            self.text.append(data)

    def lines(self) -> list[str]:
        return [line for line in "".join(self.text).split("\n") if line]


def parsed(test: unittest.TestCase, page: str) -> Page:
    """``page`` checked as one complete, balanced, inert document."""
    test.assertTrue(page.startswith("<!DOCTYPE html>\n<html lang=\"en\">\n"), page[:80])
    test.assertTrue(page.endswith("</html>\n"))
    parser = Page(test)
    parser.feed(page)
    parser.close()
    test.assertEqual(parser.stack, [])
    test.assertEqual([tag for tag, _ in parser.tags].count("html"), 1)
    test.assertIn(CSP, page)
    for tag, attrs in parser.tags:
        test.assertNotIn(tag, {"script", "link", "img", "iframe", "object", "embed", "base", "form", "a"})
        for name, _ in attrs:
            test.assertIn(name, {"lang", "charset", "http-equiv", "content", "name", "class"}, (tag, attrs))
    # Tags and attributes above come only from Pilcrow; document text is data. The head loads nothing.
    head = page.split("<body>", 1)[0].lower()
    for raw in ("@import", "url(", "http://", "https://", "javascript:"):
        test.assertNotIn(raw, head)
    return parser


def markdown_lines(report: str) -> list[str]:
    """A Markdown report's visible text, one line per heading, paragraph, list item or diff line."""
    lines: list[str] = []
    fence: tuple[str, str] | None = None  # (indent, backticks) of the open fence
    for line in report.split("\n"):
        if fence is not None:
            if line == fence[0] + fence[1]:
                fence = None
            elif line:
                lines.append(line.removeprefix(fence[0]))
            continue
        opening = re.fullmatch(r"( *)(`{3,})diff", line)
        if opening:
            fence = (opening[1], opening[2])
            continue
        if not line:
            continue
        line = re.sub(r"^(#{2,3} |- )", "", line)
        # Code spans are literal; elsewhere drop backslash escapes and decode entities.
        parts = re.split(r"(`+)(.*?)\1", line)
        shown = []
        for n, part in enumerate(parts):
            if n % 3 == 0:
                shown.append(html.unescape(re.sub(r"\\(.)", r"\1", part)))
            elif n % 3 == 2:
                shown.append(part)
        lines.append("".join(shown))
    return lines


class ReviewHtmlTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-review-html-")
        self.addCleanup(self.temp.cleanup)
        self.base = Path(self.temp.name)
        self.old = self.base / "old"
        self.new = self.base / "new"
        self.env = {**os.environ, "GIT_CEILING_DIRECTORIES": str(self.base)}
        self.env["PYTHONPATH"] = os.pathsep.join((str(PROJECT / "src"), self.env.get("PYTHONPATH", "")))

    def pilcrow(self, *args: str | Path, code: int, cwd: Path | None = None) -> subprocess.CompletedProcess[bytes]:
        result = subprocess.run([sys.executable, "-m", "pilcrow", *(str(arg) for arg in args)], cwd=cwd or self.base,
                                env=self.env, capture_output=True, timeout=120)
        self.assertEqual(result.returncode, code, f"args={args!r}\nstdout={result.stdout!r}\nstderr={result.stderr!r}")
        self.assertNotIn(b"Traceback", result.stderr)
        return result

    def formats(self, *args: str | Path, code: int, cwd: Path | None = None) -> tuple[str, str]:
        """The Markdown and HTML reports of ``review ARGS``, checked against each other and against text:
        the same exit code and stderr in every format, the same visible lines in Markdown and HTML,
        and the same HTML bytes on a second run."""
        text = self.pilcrow("review", *args, code=code, cwd=cwd)
        markdown = self.pilcrow("review", "--format", "markdown", *args, code=code, cwd=cwd)
        page = self.pilcrow("review", "--format", "html", *args, code=code, cwd=cwd)
        self.assertEqual(markdown.stderr, text.stderr)
        self.assertEqual(page.stderr, text.stderr)
        self.assertEqual(self.pilcrow("review", "--format", "html", *args, code=code, cwd=cwd).stdout, page.stdout)
        md, printed = markdown.stdout.decode("utf-8"), page.stdout.decode("utf-8")
        if md:  # nothing is printed only when every document failed; the page then says so
            self.assertEqual(parsed(self, printed).lines(), markdown_lines(md))
        return md, printed

    def doc(self, path: Path, *sentences: str) -> None:
        make_docx(path, "".join(paragraph(s) for s in sentences))

    def edited(self, path: Path, lines: list[str], comment: str, target: str, label: str = "A link",
               alt: str | None = None) -> None:
        """A document with prose ``lines``, a comment on "Commented.", a link and, with ``alt``, a picture."""
        body = "".join(paragraph(line) for line in lines)
        body += f"<w:p>{start('1')}{run('Commented.')}{end('1')}</w:p>"
        body += f'<w:p><w:hyperlink r:id="link">{run(label)}</w:hyperlink></w:p>'
        extra = {"word/comments.xml": comments_part({"1": comment})}
        relationships = COMMENTS_REL + (f'<Relationship Id="link" Type="{R}/hyperlink" '
                                        f'Target="{html.escape(target)}" TargetMode="External"/>')
        if alt is not None:
            body += f"<w:p><w:r>{described_picture('rId5', alt)}</w:r></w:p>"
            extra["word/media/image1.png"] = "image bytes"
            relationships += image_rel("rId5", "media/image1.png")
        make_docx(path, body, extra=extra, relationships=relationships)

    def folders(self) -> None:
        """Two folders with every kind of entry: an edited document (prose edits, a moved and edited
        block, an invisible change, a comment and a link change), a likely rename, an identical
        rename, an added, a removed and an unreadable document."""
        self.edited(self.old / "a.docx", ["The supplier shall deliver the goods within 30 days.", STAY[0], *MOVED,
                                          *STAY[1:], "Payment is due on receipt."],
                    "Check this.", "https://example.invalid/first")
        self.edited(self.new / "a.docx", ["The supplier may deliver the goods within 60 days.", STAY[0], *STAY[1:],
                                          MOVED[0], "Clause two moved as well.", MOVED[2],
                                          "Payment is due​ on receipt."],
                    "Check this again.", "https://example.invalid/second")
        self.doc(self.old / "r.docx", *CLAUSES)
        self.doc(self.new / "r v2.docx", *CLAUSES[:3], "This agreement is governed by the laws of Scotland.")
        self.doc(self.old / "gone.docx", "To be removed.")
        self.doc(self.new / "added.docx", "A new document.")
        self.doc(self.old / "same.docx", "Same file.")
        (self.new / "sub").mkdir()
        shutil.copyfile(self.old / "same.docx", self.new / "sub" / "same.docx")
        self.doc(self.old / "z.docx", "Readable.")
        (self.new / "z.docx").write_bytes(b"not a zip")

    def test_folder_review_says_what_markdown_says_in_one_page(self) -> None:
        self.folders()
        for marks in ((), ("--word-diff",)):
            md, page = self.formats(*marks, "old", "new", code=2)
            parser = parsed(self, page)
            for heading in ("Prose", "Moved prose", "Invisible changes", "Comments", "Hyperlinks"):
                self.assertIn(f"<h3>{heading}</h3>", page)
            for entry in ("Added:", "Removed:", "Renamed:", "compared as a likely rename"):
                self.assertIn(entry, page)
            self.assertNotIn("z.docx", page)  # the unreadable document is an error on stderr only
            self.assertEqual(page.count("<html"), 1)
            self.assertEqual([tag for tag, _ in parser.tags].count("body"), 1)
            self.assertIn(f"<title>Review: {Path('old')} → {Path('new')}</title>", page)
            self.assertIn("zero-width space (U+200B) added", page)
            # Changed lines keep their visible prefix and are classed by it.
            self.assertIn('<span class="ln add">+The supplier may deliver' if not marks else
                          '<span class="ln mod">~ The supplier <del><span class="b">[-</span>shall', page)
            self.assertIn('<span class="ln hunk">@@ ', page)
        # With --word-diff, the edited moved line is a marked line in a diff under its list item.
        self.assertIn('<span class="ln mod">~ Clause two <del><span class="b">[-</span>moves too'
                      '<span class="b">-]</span></del><ins><span class="b">{+</span>moved as well'
                      '<span class="b">+}</span></ins>.\n</span>', page)
        self.assertIn('<span class="mk mod">~</span> old lines 5–9 → new lines 13–17, 1 line changed:<pre class="diff">', page)

    def test_single_and_revision_reviews(self) -> None:
        self.old.mkdir()
        self.new.mkdir()
        self.edited(self.old / "a.docx", ["Before.", "Same."], "Note.", "https://example.invalid/a")
        self.edited(self.new / "a.docx", ["After.", "Same."], "Note.", "https://example.invalid/a")
        _, page = self.formats(self.old / "a.docx", self.new / "a.docx", code=1)
        self.assertIn(f"<title>Review: {self.old / 'a.docx'} → {self.new / 'a.docx'}</title>", page)
        self.assertIn('<span class="ln del">-Before.\n</span><span class="ln add">+After.\n</span>', page)
        # No change: still one page, with the caveat.
        _, page = self.formats(self.old / "a.docx", self.old / "a.docx", code=0)
        self.assertIn("<p>Prose: no changes</p>", page)
        self.assertIn("No supported prose or review changes detected", page)
        # An unreadable side: an error and no page, as with text.
        (self.new / "bad.docx").write_bytes(b"not a zip")
        result = self.pilcrow("review", "--format", "html", self.old / "a.docx", self.new / "bad.docx", code=2)
        self.assertEqual(result.stdout, b"")
        if shutil.which("git") is None:
            return
        repo = self.base / "repo"
        repo.mkdir()
        for args in (("init", "-q", "-b", "main"), ("config", "user.name", "Pilcrow Test"),
                     ("config", "user.email", "pilcrow@example.invalid"), ("config", "commit.gpgsign", "false")):
            subprocess.run(["git", *args], cwd=repo, env=self.env, check=True, capture_output=True)

        def commit(message: str) -> None:
            for args in (("add", "-A"), ("commit", "-q", "--allow-empty", "-m", message)):
                subprocess.run(["git", *args], cwd=repo, env=self.env, check=True, capture_output=True)
        shutil.copyfile(self.old / "a.docx", repo / "a.docx")
        self.doc(repo / "b.docx", "Removed later.")
        commit("one")
        shutil.copyfile(self.new / "a.docx", repo / "a.docx")
        (repo / "b.docx").unlink()
        self.doc(repo / "c.docx", "Added later.")
        commit("two")
        _, page = self.formats("--rev", "HEAD~1", "--rev", "HEAD", "a.docx", code=1, cwd=repo)
        self.assertIn("<title>Review: HEAD~1:a.docx → HEAD:a.docx</title>", page)
        _, page = self.formats("--rev", "HEAD~1..HEAD", "--all", code=1, cwd=repo)
        self.assertIn("<title>Review: HEAD~1 → HEAD</title>", page)
        self.assertIn("<h2>Added: <code>HEAD:c.docx</code></h2>", page)
        self.assertIn("<h2>Removed: <code>HEAD~1:b.docx</code></h2>", page)
        _, page = self.formats("--rev", "HEAD", "--all", code=0, cwd=repo)
        self.assertIn("<title>Review: HEAD → work tree</title>", page)
        self.assertIn("<p>No DOCX documents changed.</p>", page)
        # Conflict reports are the next slice.
        for args in (("--conflict", "a.docx"), ("--conflict", "--all")):
            result = self.pilcrow("review", "--format", "html", *args, code=2, cwd=repo)
            self.assertEqual(result.stdout, b"")
            self.assertEqual(result.stderr.decode("utf-8").strip(),
                             "error: --format html is not available with --conflict yet")

    def test_empty_and_unreadable_listings_are_still_one_page(self) -> None:
        self.old.mkdir()
        self.new.mkdir()
        _, page = self.formats("old", "new", code=0)
        self.assertIn("<p>No DOCX documents changed.</p>", page)
        self.doc(self.old / "a.docx", "Readable.")
        (self.new / "a.docx").write_bytes(b"not a zip")
        md, page = self.formats("old", "new", code=2)
        self.assertEqual(md, "")
        self.assertEqual(parsed(self, page).lines(), ["No changed DOCX document could be read; nothing to compare."])

    def test_hostile_document_text_is_escaped_and_inert(self) -> None:
        self.old.mkdir()
        self.new.mkdir()
        self.edited(self.old / "a.docx", ["Body."], "Plain.", "https://example.invalid/", alt="A cat.")
        self.edited(self.new / "a.docx", ["Body.", HOSTILE], HOSTILE, "javascript:alert(3)//<b>&amp;",
                    label="Link " + HOSTILE, alt=HOSTILE)
        for marks in ((), ("--word-diff",)):
            _, page = self.formats(*marks, "old/a.docx", "new/a.docx", code=1)
            escaped = html.escape(HOSTILE, quote=True)
            self.assertIn(f'<span class="ln add">+{escaped}\n</span>', page)  # a literal mark is never marked up
            for section in ("Comments", "Hyperlinks", "Images"):
                part = page.split(f"<h3>{section}</h3>", 1)[1].split("</ul>", 1)[0]
                self.assertIn(escaped, part)
            self.assertIn("javascript:alert(3)//&lt;b&gt;&amp;amp;", page)
            # Without the tags Pilcrow writes, no markup character is left: all document text was escaped.
            body = page.split("<body>", 1)[1].rsplit("</body>", 1)[0]
            text = re.sub(r'</?(?:section|h2|h3|pre|span|ul|li|p|code|del|ins)(?: class="[a-z ]+")?>', "", body)
            for raw in ("<", ">", '"', "'"):
                self.assertNotIn(raw, text)
            self.assertNotIn("<del>", page)
            self.assertNotIn("<ins>", page)

    def test_word_marks_read_back_unambiguously(self) -> None:
        self.assertEqual(marked("~ a [-b-]{+c+} d"),
                         '~ a <del><span class="b">[-</span>b<span class="b">-]</span></del>'
                         '<ins><span class="b">{+</span>c<span class="b">+}</span></ins> d')
        # A removed run ending in "-" or "[" and an added one ending in "+" close at their own bracket.
        self.assertEqual(marked("[-x--][-y[-]{+z++}"),
                         '<del><span class="b">[-</span>x-<span class="b">-]</span></del>'
                         '<del><span class="b">[-</span>y[<span class="b">-]</span></del>'
                         '<ins><span class="b">{+</span>z+<span class="b">+}</span></ins>')
        self.assertEqual(marked("{+<b>⟨U+200B⟩&+}"),
                         '<ins><span class="b">{+</span>&lt;b&gt;⟨U+200B⟩&amp;<span class="b">+}</span></ins>')


if __name__ == "__main__":
    unittest.main()
