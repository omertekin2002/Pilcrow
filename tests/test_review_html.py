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
from collections.abc import Callable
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
    from .test_review_conflict import FIRST, LFS, NO_BASE, SECOND, THIRD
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
    from test_review_conflict import FIRST, LFS, NO_BASE, SECOND, THIRD  # type: ignore[no-redef]

CSP = "<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; style-src 'unsafe-inline'\">"
VOID = {"meta", "br", "hr", "img", "input", "link", "wbr"}
BLOCKS = {"h2", "h3", "h4", "p", "li", "pre", "ul", "section"}
HOSTILE = '<script>alert(1)</script> "><img src=x onerror=alert(2)> &amp; [-x-] {+y+}'
MOVED = ["Clause one moves.", "Clause two moves too.", "Clause three moves along."]
# The tags Pilcrow writes in a page's body; once they are removed, no markup character may be left.
TAGS = re.compile(r'</?(?:section|h2|h3|h4|pre|span|ul|li|p|code|del|ins)(?: class="[a-z ]+")?>')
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
        opening = re.fullmatch(r"( *)(`{3,})(?:diff|text)", line)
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
        if md:  # nothing is printed only when a single review's input failed, and then there is no page
            self.assertEqual(parsed(self, printed).lines(), markdown_lines(md))
        return md, printed

    def doc(self, path: Path, *sentences: str) -> None:
        make_docx(path, "".join(paragraph(s) for s in sentences))

    def repository(self) -> Path:
        """An empty repository whose DOCX files never merge line by line, as ``pilcrow setup`` leaves it."""
        if shutil.which("git") is None:
            self.skipTest("git is not installed")
        repo = self.base / "repo"
        repo.mkdir()
        for args in (("init", "-q", "-b", "main"), ("config", "user.name", "Pilcrow Test"),
                     ("config", "user.email", "pilcrow@example.invalid"), ("config", "commit.gpgsign", "false"),
                     ("config", "maintenance.auto", "false"), ("config", "gc.auto", "0"),
                     ("config", "rerere.enabled", "false")):
            self.git(repo, *args)
        (repo / ".gitattributes").write_text("*.[dD][oO][cC][xX] -merge\n", encoding="utf-8")
        return repo

    def git(self, repo: Path, *args: str, code: int = 0) -> str:
        result = subprocess.run(["git", *args], cwd=repo, env=self.env, capture_output=True, timeout=60)
        self.assertEqual(result.returncode, code, result.stderr)
        return result.stdout.decode("utf-8")

    def commit(self, repo: Path, message: str) -> None:
        self.git(repo, "add", "-A")
        self.git(repo, "commit", "-q", "--allow-empty", "-m", message)

    def conflicted(self, repo: Path, base: Callable[[], None], theirs: Callable[[], None],
                   ours: Callable[[], None], *merge: str) -> None:
        """Commit ``base``, then ``theirs`` on feature and ``ours`` on main, and merge feature into main,
        which conflicts."""
        base()
        self.commit(repo, "base")
        self.git(repo, "checkout", "-q", "-b", "feature")
        theirs()
        self.commit(repo, "feature")
        self.git(repo, "checkout", "-q", "main")
        ours()
        self.commit(repo, "main")
        self.git(repo, "merge", "-q", *merge, "feature", code=1)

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
            # The unreadable document is an error on stderr and an entry of its own, last in path order.
            self.assertTrue(self.body(page).endswith(
                f'<section class="doc">\n<h2>Could not be read: <code>{html.escape(str(Path("new", "z.docx")))}'
                "</code></h2>\n<p>cannot read DOCX: not a ZIP-based DOCX package; finish saving, check permissions, "
                "and retry</p>\n</section>"), page)
            self.assertIn(f"## Could not be read: `{Path('new', 'z.docx')}`\n\ncannot read DOCX\\: ", md)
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
        repo = self.repository()
        shutil.copyfile(self.old / "a.docx", repo / "a.docx")
        self.doc(repo / "b.docx", "Removed later.")
        self.commit(repo, "one")
        shutil.copyfile(self.new / "a.docx", repo / "a.docx")
        (repo / "b.docx").unlink()
        self.doc(repo / "c.docx", "Added later.")
        self.commit(repo, "two")
        _, page = self.formats("--rev", "HEAD~1", "--rev", "HEAD", "a.docx", code=1, cwd=repo)
        self.assertIn("<title>Review: HEAD~1:a.docx → HEAD:a.docx</title>", page)
        _, page = self.formats("--rev", "HEAD~1..HEAD", "--all", code=1, cwd=repo)
        self.assertIn("<title>Review: HEAD~1 → HEAD</title>", page)
        self.assertIn("<h2>Added: <code>HEAD:c.docx</code></h2>", page)
        self.assertIn("<h2>Removed: <code>HEAD~1:b.docx</code></h2>", page)
        _, page = self.formats("--rev", "HEAD", "--all", code=0, cwd=repo)
        self.assertIn("<title>Review: HEAD → work tree</title>", page)
        self.assertIn("<p>No DOCX documents changed.</p>", page)

    def body(self, page: str) -> str:
        return page.split("<body>\n", 1)[1].rsplit("\n</body>", 1)[0]

    def test_a_three_way_conflict_says_what_markdown_says_in_one_page(self) -> None:
        repo = self.repository()
        doc, link = repo / "doc.docx", "https://example.invalid/a"
        self.conflicted(repo, lambda: self.edited(doc, [FIRST, SECOND, THIRD], "Note.", link),
                        lambda: self.edited(doc, [FIRST.replace("shall", "may"), SECOND, THIRD], "Theirs note.", link),
                        lambda: self.edited(doc, [FIRST.replace("30", "60"), SECOND, THIRD], "Ours note.", link))
        for marks in ((), ("--word-diff",)):
            _, page = self.formats(*marks, "--conflict", "doc.docx", code=1, cwd=repo)
            self.assertIn("<title>Conflict: doc.docx</title>", page)
            self.assertTrue(self.body(page).startswith(
                '<section class="doc">\n<h2>Conflict: <code>doc.docx</code></h2>\n'
                "<p>Stages: stage 1: base, stage 2: ours, stage 3: theirs</p>\n<p>Operation: merge MERGE_HEAD "),
                page)
            self.assertIn('<h3>Both sides changed</h3>\n<pre class="diff"><span class="ln mod">~ base line 1:\n</span>'
                          f'<span class="ln ctx">  base: {FIRST}\n</span>', page)
            self.assertIn("<p>Review metadata changed on both sides: Comments</p>\n<p class=\"closing\">Only ", page)
            self.assertNotIn("No prose line was changed on both sides.", page)
            self.assertEqual(page.count('<section class="side">'), 2)
            for label in ("Ours (base → stage 2)", "Theirs (base → stage 3)"):
                self.assertIn(f'<section class="side">\n<h3>{label}: <code>doc.docx</code></h3>\n<h4>Prose</h4>', page)
            self.assertEqual(page.count("<h4>Comments</h4>"), 2)
            self.assertIn("&quot;Ours note.&quot;", page)
        self.assertIn('within <del><span class="b">[-</span>30<span class="b">-]</span></del>'
                      '<ins><span class="b">{+</span>60<span class="b">+}</span></ins> days.', page)
        self.assertIn('The supplier <del><span class="b">[-</span>shall<span class="b">-]</span></del>', page)

    def test_conflict_all_with_modify_delete_and_add_add_is_one_page_in_path_order(self) -> None:
        repo = self.repository()

        def base() -> None:
            self.doc(repo / "a.docx", FIRST, SECOND, THIRD)
            self.doc(repo / "m.docx", FIRST, SECOND)

        def theirs() -> None:
            self.doc(repo / "a.docx", FIRST, SECOND, "Disputes go to court.")
            (repo / "m.docx").unlink()
            self.doc(repo / "n.docx", "Theirs adds it.")

        def ours() -> None:
            self.doc(repo / "a.docx", FIRST.replace("30", "60"), SECOND, THIRD)
            self.doc(repo / "m.docx", FIRST.replace("30", "60"), SECOND)
            self.doc(repo / "n.docx", "Ours adds it.")
        # DOCX packages share most of their bytes: keep Git from pairing the deleted m with the added n.
        self.conflicted(repo, base, theirs, ours, "-X", "no-renames")
        for marks in ((), ("--word-diff",)):
            _, page = self.formats(*marks, "--conflict", "--all", code=1, cwd=repo)
            self.assertIn("<title>Conflicted DOCX documents</title>", page)
            self.assertEqual(re.findall(r"<h2>Conflict: <code>(.*?)</code></h2>", page), ["a.docx", "m.docx", "n.docx"])
            self.assertIn("<p>No prose line was changed on both sides.</p>", page)
            self.assertNotIn("Both sides changed", page)
            self.assertIn("<p>Stages: stage 1: base, stage 2: ours</p>", page)
            self.assertIn("<p>Theirs (stage 3) deleted the document; ours (stage 2) changed it.</p>", page)
            self.assertIn("<p>Stages: stage 2: ours, stage 3: theirs</p>", page)
            self.assertIn(f"<p>{NO_BASE}</p>", page)
            self.assertIn("<h3>Ours → theirs (stage 2 → stage 3): <code>n.docx</code></h3>", page)
            # Each document's part is the body of its own --conflict PATH page.
            parts = []
            for path in ("a.docx", "m.docx", "n.docx"):
                _, single = self.formats(*marks, "--conflict", path, code=1, cwd=repo)
                self.assertIn(f"<title>Conflict: {path}</title>", single)
                parts.append(self.body(single))
            self.assertEqual(self.body(page), "\n".join(parts))

    def test_conflict_all_is_a_page_when_nothing_is_conflicted_or_readable(self) -> None:
        repo = self.repository()
        self.doc(repo / "a.docx", FIRST)
        self.doc(repo / "b.docx", FIRST)
        self.commit(repo, "base")
        _, page = self.formats("--conflict", "--all", code=0, cwd=repo)
        self.assertEqual(parsed(self, page).lines(), ["No conflicted DOCX documents."])
        self.git(repo, "checkout", "-q", "-b", "feature")
        self.doc(repo / "a.docx", FIRST.replace("shall", "may"))
        (repo / "b.docx").write_bytes(LFS)
        self.commit(repo, "feature")
        self.git(repo, "checkout", "-q", "main")
        self.doc(repo / "a.docx", FIRST.replace("30", "60"))
        self.doc(repo / "b.docx", "Ours.")
        self.commit(repo, "main")
        self.git(repo, "merge", "-q", "feature", code=1)
        # One document cannot be read: the other is still reported, and the error is on stderr.
        md, page = self.formats("--conflict", "--all", code=2, cwd=repo)
        self.assertEqual(re.findall(r"<h2>Conflict: <code>(.*?)</code></h2>", page), ["a.docx"])
        # ...and named in the report, after a.docx, with the reason the error gives.
        self.assertTrue(self.body(page).endswith(
            '<section class="doc">\n<h2>Could not be reviewed: <code>b.docx, stage 3 (theirs)</code></h2>\n'
            "<p>cannot read DOCX: it is a Git LFS pointer, not the document; Pilcrow reads committed documents "
            "without Git LFS, so documents stored in Git LFS can&#x27;t be reviewed from history</p>\n</section>"), page)
        self.assertTrue(md.endswith("\n## Could not be reviewed: `b.docx, stage 3 (theirs)`\n\ncannot read DOCX\\: "
                                    "it is a Git LFS pointer, not the document; Pilcrow reads committed documents "
                                    "without Git LFS, so documents stored in Git LFS can't be reviewed from history\n"),
                        md)
        result = self.pilcrow("review", "--format", "html", "--conflict", "--all", code=2, cwd=repo)
        self.assertTrue(result.stderr.decode("utf-8").startswith("error: b.docx, stage 3 (theirs): "), result.stderr)
        # The single-path form prints no page, as with text.
        result = self.pilcrow("review", "--format", "html", "--conflict", "b.docx", code=2, cwd=repo)
        self.assertEqual(result.stdout, b"")
        # Every conflicted document fails: still one page, which names each one.
        self.git(repo, "checkout", "-q", "--ours", "--", "a.docx")
        self.git(repo, "add", "a.docx")
        md, page = self.formats("--conflict", "--all", code=2, cwd=repo)
        self.assertTrue(md.startswith("## Could not be reviewed: `b.docx, stage 3 (theirs)`\n"), md)
        self.assertEqual(parsed(self, page).lines()[0], "Could not be reviewed: b.docx, stage 3 (theirs)")
        self.assertEqual(page.count('<section class="doc">'), 1)

    def test_hostile_strings_in_a_conflict_are_escaped_and_inert(self) -> None:
        repo = self.repository()
        # Windows file names cannot hold < > or ".
        name = "a &amp; 'b'" + (' <"c">' if os.name != "nt" else "") + ".docx"
        doc = repo / name
        self.conflicted(repo, lambda: self.edited(doc, ["Body."], "Plain.", "https://example.invalid/"),
                        lambda: self.edited(doc, ["Body.", HOSTILE], HOSTILE, "javascript:alert(3)//<b>&amp;",
                                            label="Link " + HOSTILE),
                        lambda: self.edited(doc, ["Body.", HOSTILE + " ours"], "Ours " + HOSTILE,
                                            "https://example.invalid/</script>"))
        escaped = html.escape(HOSTILE, quote=True)
        for args in (("--conflict", name), ("--conflict", "--all")):
            for marks in ((), ("--word-diff",)):
                _, page = self.formats(*marks, *args, code=1, cwd=repo)
                self.assertIn(f"<h2>Conflict: <code>{html.escape(name)}</code></h2>", page)
                self.assertIn(f'<span class="ln ctx">  theirs: {escaped}\n</span>', page)  # the overlap
                self.assertIn(f'<span class="ln add">+{escaped}\n</span>', page)  # a literal mark is never marked up
                self.assertIn(f"<h3>Theirs (base → stage 3): <code>{html.escape(name)}</code></h3>", page)
                for section in ("Comments", "Hyperlinks"):
                    part = page.split(f"<h4>{section}</h4>", 2)[2].split("</ul>", 1)[0]  # theirs
                    self.assertIn(escaped, part)
                self.assertIn("javascript:alert(3)//&lt;b&gt;&amp;amp;", page)
                text = TAGS.sub("", self.body(page))
                for raw in ("<", ">", '"', "'"):
                    self.assertNotIn(raw, text)
                self.assertNotIn("<del>", page)
                self.assertNotIn("<ins>", page)
        self.assertIn(f"<title>Conflict: {html.escape(name)}</title>", self.formats("--conflict", name, code=1, cwd=repo)[1])

    def test_empty_and_unreadable_listings_are_still_one_page(self) -> None:
        self.old.mkdir()
        self.new.mkdir()
        _, page = self.formats("old", "new", code=0)
        self.assertIn("<p>No DOCX documents changed.</p>", page)
        self.doc(self.old / "a.docx", "Readable.")
        (self.new / "a.docx").write_bytes(b"not a zip")
        md, page = self.formats("old", "new", code=2)
        reason = "cannot read DOCX: not a ZIP-based DOCX package; finish saving, check permissions, and retry"
        self.assertEqual(md, f"## Could not be read: `{Path('new', 'a.docx')}`\n\n{reason.replace(':', chr(92) + ':')}\n")
        self.assertEqual(parsed(self, page).lines(), [f"Could not be read: {Path('new', 'a.docx')}", reason])

    def test_hostile_names_of_unreadable_documents_are_escaped(self) -> None:
        self.old.mkdir()
        self.new.mkdir()
        # Windows file names cannot hold < > * or ".
        name = "a &amp; `b`" + (' *c* <"d">' if os.name != "nt" else "") + ".docx"
        self.doc(self.old / name, "Readable.")
        (self.new / name).write_bytes(b"not a zip")
        label = str(Path("new", name))
        text = self.pilcrow("review", "old", "new", code=2)
        error = text.stderr.decode("utf-8").splitlines()[0]
        self.assertEqual(error, f"error: {label}: cannot read DOCX: not a ZIP-based DOCX package; "
                                "finish saving, check permissions, and retry")
        self.assertEqual(text.stdout.decode("utf-8"), f"Could not be read: {error.removeprefix('error: ')}\n")
        md, page = self.formats("old", "new", code=2)
        self.assertTrue(md.startswith(f"## Could not be read: ``{label}``\n\n"), md)  # a longer code span
        self.assertIn(f"<h2>Could not be read: <code>{html.escape(label, quote=True)}</code></h2>", page)
        visible = TAGS.sub("", self.body(page))
        for raw in ("<", ">", '"'):
            self.assertNotIn(raw, visible)
        self.assertEqual(parsed(self, page).lines()[0], f"Could not be read: {label}")
        if shutil.which("git") is None:
            return
        # The same entry in review --rev ... --all, for a committed blob and for a work-tree file.
        repo = self.repository()
        self.doc(repo / name, "Readable.")
        self.commit(repo, "one")
        (repo / name).write_bytes(b"not a zip")
        md, page = self.formats("--rev", "HEAD", "--all", code=2, cwd=repo)
        self.assertTrue(md.startswith(f"## Could not be read: ``{name}``\n\n"), md)
        self.assertIn(f"<h2>Could not be read: <code>{html.escape(name, quote=True)}</code></h2>", page)
        self.commit(repo, "two")
        md, page = self.formats("--rev", "HEAD~1", "--rev", "HEAD", "--all", code=2, cwd=repo)
        self.assertTrue(md.startswith(f"## Could not be read: ``HEAD:{name}``\n\n"), md)
        self.assertIn(f"<h2>Could not be read: <code>HEAD:{html.escape(name, quote=True)}</code></h2>", page)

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
            text = TAGS.sub("", body)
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
