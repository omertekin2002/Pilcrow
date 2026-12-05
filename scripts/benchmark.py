"""Time extraction of a generated large document and of one very long paragraph, the review
of 20 scattered one-word edits to the large document, and the whole review of a document
of as many pages against a copy with its pages in reverse order.

Usage (Pilcrow must be importable by this Python, e.g. after ``pip install .``)::

    python scripts/benchmark.py                      # 500 pages, a 4,000-sentence paragraph
    python scripts/benchmark.py --pages 1000 --sentences 20000
    python scripts/benchmark.py --keep DIR           # also leave the generated DOCX files in DIR

The documents are generated deterministically in a temporary directory with the standard
library only. This is a manual tool for spotting slow paths, not a CI gate: timings
depend on the machine.
"""

import argparse
import tempfile
import time
from pathlib import Path
from xml.sax.saxutils import escape
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

from pilcrow.extract import extract
from pilcrow.review import MOVED, build, prose_diff

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_R = "http://schemas.openxmlformats.org/package/2006/relationships"
PARAGRAPHS_PER_PAGE = 13
SENTENCE = ("Section {n} cites Dr. Smith et al. and J. R. R. Tolkien, e.g. on pp. {n}-{m}, "
            "and the U.S.A. figures of 3.14 percent. Is that right? It is!")


def run(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def paragraph(content: str, properties: str = "") -> str:
    return f"<w:p>{properties}{content}</w:p>"


def page(number: int) -> str:
    """Thirteen body paragraphs: a heading, prose, a list, a table, a comment and tracked changes."""
    n = number * 100
    text = SENTENCE.format(n=n, m=n + 1)
    comment = str(number)
    blocks = [
        paragraph(run(f"Chapter {number}"), '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'),
        paragraph(run(text) + run(" " + SENTENCE.format(n=n + 2, m=n + 3))),
        paragraph(f'<w:commentRangeStart w:id="{comment}"/>' + run(text)
                  + f'<w:commentRangeEnd w:id="{comment}"/><w:r><w:commentReference w:id="{comment}"/></w:r>'),
        paragraph(run("Kept words. ")
                  + f'<w:ins w:id="{number * 2}" w:author="Ada" w:date="2024-01-02T03:04:05Z">{run("Inserted words. ")}</w:ins>'
                  + f'<w:del w:id="{number * 2 + 1}" w:author="Ben" w:date="2024-01-03T03:04:05Z">'
                    '<w:r><w:delText>Deleted words.</w:delText></w:r></w:del>'),
    ]
    for item in range(3):
        blocks.append(paragraph(run(f"List item {item}. {text}"),
                                f'<w:pPr><w:numPr><w:ilvl w:val="{item % 2}"/><w:numId w:val="1"/></w:numPr></w:pPr>'))
    rows = "".join(
        "<w:tr>" + "".join(f"<w:tc>{paragraph(run(f'Cell {row}-{col}. Value {n + col}.'))}</w:tc>"
                           for col in range(2)) + "</w:tr>"
        for row in range(2))
    blocks.append(f"<w:tbl>{rows}</w:tbl>")
    while len(blocks) < PARAGRAPHS_PER_PAGE:
        blocks.append(paragraph(run(text)))
    return "".join(blocks)


def write_docx(path: Path, body: str, comments: int = 0) -> None:
    relationships = (f'<Relationship Id="styles" Type="{R}/styles" Target="styles.xml"/>'
                     f'<Relationship Id="numbering" Type="{R}/numbering" Target="numbering.xml"/>'
                     f'<Relationship Id="comments" Type="{R}/comments" Target="comments.xml"/>')
    parts = {
        "[Content_Types].xml": (
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            '</Types>'
        ),
        "_rels/.rels": (f'<Relationships xmlns="{PKG_R}"><Relationship Id="rId1" '
                        f'Type="{R}/officeDocument" Target="word/document.xml"/></Relationships>'),
        "word/document.xml": ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                              f'<w:document xmlns:w="{W}" xmlns:r="{R}"><w:body>{body}</w:body></w:document>'),
        "word/_rels/document.xml.rels": f'<Relationships xmlns="{PKG_R}">{relationships}</Relationships>',
        "word/styles.xml": (f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:styleId="Heading1">'
                            '<w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>'),
        "word/numbering.xml": (f'<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="0">'
                               '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>'
                               '<w:lvl w:ilvl="1"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl>'
                               '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'),
        "word/comments.xml": (f'<w:comments xmlns:w="{W}">' + "".join(
            f'<w:comment w:id="{i}" w:author="Ada">{paragraph(run(f"Comment {i}. Please check e.g. the figures."))}</w:comment>'
            for i in range(comments)) + "</w:comments>"),
    }
    with ZipFile(path, "w", ZIP_DEFLATED) as archive:
        for name, content in sorted(parts.items()):
            info = ZipInfo(name, date_time=(2020, 1, 2, 3, 4, 6))
            info.compress_type = ZIP_DEFLATED
            archive.writestr(info, content.encode("utf-8"))


def timed(label: str, path: Path) -> None:
    started = time.perf_counter()
    result = extract(path)
    elapsed = time.perf_counter() - started
    lines = result.prose.count("\n")
    print(f"{label}: {elapsed:.2f} s ({path.stat().st_size / 1024:.0f} KiB DOCX, {lines} prose lines)")


def timed_review(pages: int) -> None:
    """The prose diff of the large document against a copy with 20 sentences edited by one word."""
    old = "".join(page(number) for number in range(pages))
    new = old
    step = max(1, pages // 20)
    for number in range(0, step * 20, step):
        first = f"Section {number * 100} cites"
        new = new.replace(first, f"Section {number * 100} quotes", 1)
    with tempfile.TemporaryDirectory() as temporary:
        before, after = Path(temporary, "old.docx"), Path(temporary, "new.docx")
        write_docx(before, old, comments=pages)
        write_docx(after, new, comments=pages)
        old_prose, new_prose = extract(before).prose, extract(after).prose
    for marks in (False, True):
        started = time.perf_counter()
        diff = prose_diff(old_prose, new_prose, marks)
        elapsed = time.perf_counter() - started
        removed = sum(line.startswith("-") for line in diff[2:])
        added = sum(line.startswith("+") for line in diff[2:])
        marked = sum(line.startswith("~") for line in diff[2:])
        omitted = " (cut, more lines omitted)" if diff[-1].startswith("…") else ""
        label = "review --word-diff" if marks else "review"
        print(f"{label} of 20 one-word edits to the {pages}-page document: {elapsed:.2f} s "
              f"({removed} removed, {added} added, {marked} marked lines){omitted}")


def unique_page(number: int) -> str:
    """Thirteen two-sentence paragraphs whose sentences occur nowhere else in the document."""
    return "".join(paragraph(run(f"Page {number} paragraph {k} says something. It has a second sentence {number}-{k}."))
                   for k in range(PARAGRAPHS_PER_PAGE))


def timed_reversal(pages: int) -> None:
    """The whole review (prose diff and every section) of a document of unique paragraphs against a
    copy with its pages in reverse order, so every page but one is a moved block."""
    with tempfile.TemporaryDirectory() as temporary:
        before, after = Path(temporary, "old.docx"), Path(temporary, "new.docx")
        write_docx(before, "".join(unique_page(number) for number in range(pages)))
        write_docx(after, "".join(unique_page(number) for number in reversed(range(pages))))
        old, new = extract(before), extract(after)
    for marks in (False, True):
        started = time.perf_counter()
        report = build(old, new, marks)
        elapsed = time.perf_counter() - started
        moved = next((s.size for s in report.sections if s.title == MOVED), 0)
        label = "review --word-diff" if marks else "review"
        print(f"{label} of a {pages}-page document with its pages reversed: {elapsed:.2f} s "
              f"({moved} moved blocks)")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("--pages", type=int, default=500, help="pages in the large document (default 500)")
    parser.add_argument("--sentences", type=int, default=4000,
                        help="sentences in the single long paragraph (default 4000)")
    parser.add_argument("--keep", type=Path, help="write the DOCX files to this directory and keep them")
    args = parser.parse_args()

    with tempfile.TemporaryDirectory() as temporary:
        directory = args.keep or Path(temporary)
        directory.mkdir(parents=True, exist_ok=True)
        large = directory / f"large-{args.pages}-pages.docx"
        write_docx(large, "".join(page(number) for number in range(args.pages)), comments=args.pages)
        long = directory / f"long-paragraph-{args.sentences}-sentences.docx"
        text = " ".join(SENTENCE.format(n=n, m=n + 1) for n in range((args.sentences + 2) // 3))
        write_docx(long, paragraph(run(text)))

        timed(f"{args.pages}-page document ({args.pages * PARAGRAPHS_PER_PAGE} body blocks)", large)
        timed(f"one paragraph of about {args.sentences} sentences ({len(text)} characters)", long)
    timed_review(args.pages)
    timed_reversal(args.pages)


if __name__ == "__main__":
    main()
