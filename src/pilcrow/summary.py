"""Write the GitHub Action's job summary: a review of each DOCX a push or pull request changed.

Internal to the Action (``action.yml``), not a ``pilcrow`` subcommand::

    python -m pilcrow.summary --base REV --root ROOT --mode outline|full [--word-diff] --output FILE

It compares from the merge base of the base revision and ``HEAD``, as GitHub's Files
changed view does, so edits made on the base branch after ``HEAD`` forked from it are
not reported as ``HEAD``'s own changes.

Read-only: it lists changed documents and reads both sides with read-only Git
plumbing, and writes no file except ``--output``. Problems with the base revision
or a single document become an explanation in the summary and a ``::warning::``
annotation, never a failed job: the Action's outcome stays ``pilcrow check``'s.

``outline`` publishes no document text: only paths, statuses, and the titles of the
report sections that differ, with counts. ``full`` publishes each document's
``pilcrow review --format markdown`` report. ``--word-diff`` (the Action's
``word-diff`` input) marks the changed words of replaced prose lines that pair up,
as ``pilcrow review --word-diff`` does; it changes only ``full`` reports, and
``outline`` output is the same with or without it.

A removed and an added document are paired as ``pilcrow review --rev … --all``
pairs them (``renames.listed``) and shown as one entry at the added path: a
rename of an identical file, or the two compared as a likely rename. A document
that cannot be read for pairing stays added or removed, with a warning.
``--no-renames`` (for tests; not an Action input) turns pairing off.
"""

from __future__ import annotations

import argparse
import os
import re
import sys
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from pathlib import Path

from .extract import MAX_PACKAGE_BYTES, Extraction, extract
from .files import changed, git_output, merge_base, read_blob, resolve
from .renames import IDENTICAL, LIKELY, Pair, Pairing, evidence, heading, listed
from .review import Report, build, code, escape, markdown

MODES = ("outline", "full")
SHORT = 7  # commit IDs in the summary are shortened to this many characters, as on GitHub
# GitHub refuses a step summary over 1 MiB. Reports stop at BUDGET bytes; the lines
# that list the documents left out stop at LIMIT, then one line counts the rest.
BUDGET = 900_000
LIMIT = 1_000_000
TITLE = "## Pilcrow review summary"
FULL_NOTE = ("**This summary includes document text.** Anyone who can view this workflow run can read it. "
             "Use `summary: outline` to publish only which documents and sections changed.")
OMITTED = "report omitted: summary size limit"


@dataclass
class Document:
    """One changed DOCX: its path relative to the root, and what the summary says about it."""

    path: str
    status: str  # changed, no supported changes, added, removed, could not be read, or a pair's wording
    report: Report | None = None
    error: str | None = None
    pair: Pair | None = None  # a removed document this one pairs with, shown in its place


def shown(value: str) -> str:
    """``value`` as valid Unicode: bytes of a file name that are not UTF-8 become backslash escapes."""
    return os.fsencode(value).decode("utf-8", "backslashreplace")


def size(text: str) -> int:
    return len(text.encode("utf-8", "backslashreplace"))


def annotate(message: str) -> None:
    """Print a GitHub Actions warning annotation, escaped so it stays one command."""
    value = message.replace("%", "%25").replace("\r", "%0D").replace("\n", "%0A")
    print(f"::warning::{value}", flush=True)


def shallow(root: Path) -> bool:
    try:
        return (git_output(root, "rev-parse", "--is-shallow-repository") or b"").strip() == b"true"
    except ValueError:
        return False


def reader(root: Path, revision: str) -> Callable[[str], Extraction]:
    """Read a path's DOCX at ``revision``, from the repository that listed the path."""
    def read(path: str) -> Extraction:
        return extract(read_blob(root, revision, path, MAX_PACKAGE_BYTES))
    return read


def pairing(root: Path, listing: list[tuple[str, str]], ids: dict[str, str], base: str, head: str) -> Pairing | None:
    """Pair the listing's removed and added documents as ``pilcrow review --all`` does, or None.

    Each candidate that cannot be read is a warning annotation and stays added
    or removed; any other failure is a warning and pairs nothing."""
    try:
        found = listed(listing, ids, reader(root, base), reader(root, head))
    except Exception as exc:  # never fail the summary over pairing: list both sides instead
        annotate(f"Pilcrow did not compare removed and added documents as likely renames: "
                 f"{shown(str(exc)) or type(exc).__name__}")
        return None
    if found is not None:
        for candidate, reason in found.unreadable:
            annotate(f"Pilcrow could not read {shown(candidate.path)} to compare it as a likely rename: "
                     f"{shown(str(reason)) or type(reason).__name__}")
    return found


def paired(found: Pair, marks: bool = False) -> Document:
    """The entry for a pair, at its added path; a failed comparison is reported, not raised."""
    path, old = found.added.path, code(shown(found.removed.path))
    if found.identical:
        return Document(path, f"renamed from {old} ({IDENTICAL})", pair=found)
    status = f"{LIKELY} of {old} ({evidence(found)})"
    try:
        report = build(found.removed.read(), found.added.read(), marks)
    except Exception as exc:  # as compare(): one document must never stop the others
        return Document(path, status, error=shown(str(exc)) or type(exc).__name__, pair=found)
    return Document(path, status, report, pair=found)


def compare(root: Path, path: str, base: str, head: str, marks: bool = False) -> Document:
    """Read ``path`` at both revisions and compare them; a read error is reported, not raised.

    ``marks`` marks the changed words of replaced prose lines that pair up (``--word-diff``)."""
    try:
        # From the repository that listed the path, even if a nested repository now sits on it.
        old, new = (extract(read_blob(root, rev, path, MAX_PACKAGE_BYTES)) for rev in (base, head))
        report = build(old, new, marks)
    except Exception as exc:  # any failure, not only DocumentError: one document must never stop the others
        return Document(path, "could not be read", error=shown(str(exc)) or type(exc).__name__)
    return Document(path, "changed" if report.changed else "no supported changes", report)


def sections(report: Report) -> list[str]:
    """The titles of the sections that differ, each with its count of described lines (of moved
    blocks for Moved prose); no document text."""
    counts: dict[str, int] = {}
    for section in report.sections:
        counts[section.title] = counts.get(section.title, 0) + section.size
    return (["Prose changed"] if report.diff else []) + [f"{title} ({n})" for title, n in counts.items()]


def outline(document: Document, detail: bool) -> str:
    """One list item; read errors are detailed only when ``detail`` (they can quote package contents)."""
    line = f"- {code(shown(document.path))} — {document.status}"
    if document.error is not None:
        return f"{line}: {escape(document.error)}" if detail else (
            f"{line}: could not be compared" if document.pair is not None else line)
    if document.report is not None and document.report.changed:
        return f"{line}: {', '.join(sections(document.report))}"
    if document.pair is not None and document.report is not None:
        return f"{line}: no supported changes"
    return line


def block(document: Document, mode: str, base: str, head: str) -> str:
    if mode == "full" and document.report is not None:
        path = shown(document.path)
        old, new = f"{base}:{path}", f"{head}:{path}"
        if document.pair is None:
            return markdown(document.report, old, new).rstrip("\n")
        old = f"{base}:{shown(document.pair.removed.path)}"
        return markdown(document.report, old, new, heading(document.pair, old, new)).rstrip("\n")
    return outline(document, mode == "full")


def header(mode: str, root: str, base: str, head: str, fork: str | None = None) -> list[str]:
    """The title and the line naming both sides; ``fork`` is the merge base's ID when it is not ``base``."""
    where = f" in {code(root)}" if root != "." else ""
    old = f"{code(base)} (base)" if fork is None else f"{code(fork)} (merge base of {code(base)} and {code('HEAD')})"
    lines = [TITLE, f"Changed DOCX documents{where} from {old} to {code(head)} (head)."]
    if mode == "full":
        lines.append(FULL_NOTE)
    return lines


def problem(reason: str, plain: str | None = None) -> str:
    """A summary with no reports that says why (``reason`` in Markdown); also a warning annotation."""
    annotate(f"Pilcrow summary: no review: {plain or reason}")
    return f"{TITLE}\n\nNo review: {reason}\n"


def summarize(root: Path, base: str, mode: str, label: str = ".", marks: bool = False, renames: bool = True) -> str:
    """The summary Markdown for ``root``, shown as ``label``. Never raises for a base or document problem.

    ``marks`` (``--word-diff``) marks changed words in ``full`` reports; ``outline`` ignores it.
    ``renames`` pairs removed and added documents as ``pilcrow review --all`` does."""
    base = base.strip()
    if not base or re.fullmatch(r"0+", base):
        return problem("there is no base revision to compare with, as on the first push of a new branch.")
    try:
        head = resolve(root, "HEAD")
        if head is None:
            return problem("HEAD names no commit in this repository.")
        old = resolve(root, base)
        if old is None:
            hint = "The checkout is shallow. " if shallow(root) else ""
            hint += "Fetch history that reaches the base, for example with {} on actions/checkout."
            return problem(f"the base revision {code(shown(base))} is not in this checkout. " + hint.format(code("fetch-depth: 0")),
                           f"the base revision {base} is not in this checkout. " + hint.format("fetch-depth: 0"))
        # Compare from where HEAD forked from the base, not from the base's tip: otherwise edits made on
        # the base branch since then would show as HEAD's changes, reversed. Equal when base is an ancestor.
        fork = merge_base(root, old, head)
        if fork is None:
            if shallow(root):
                hint = ("The checkout is shallow, so it may not reach their common ancestor. "
                        "Fetch more history, for example with {} on actions/checkout.")
            else:
                hint = "The base and HEAD have unrelated histories."
            return problem(f"the base revision {code(shown(base))} and {code('HEAD')} have no common ancestor in this "
                           "checkout. " + hint.format(code("fetch-depth: 0")),
                           f"the base revision {base} and HEAD have no common ancestor in this checkout. "
                           + hint.format("fetch-depth: 0"))
        ids: dict[str, str] = {}
        listing = changed(root, fork, head, ids=ids)
    except ValueError as exc:  # Git missing, not a repository, or a failed diff
        return problem(f"Git could not list the changes: {escape(str(exc))}", f"Git could not list the changes: {exc}")
    short_base, short_head = fork[:SHORT], head[:SHORT]
    lines = header(mode, label, old[:SHORT], short_head, None if fork == old else short_base)
    if not listing:
        return "\n\n".join([*lines, "No DOCX documents changed."]) + "\n"
    marks = marks and mode == "full"
    found = pairing(root, listing, ids, fork, head) if renames else None
    pairs = {} if found is None else {p.added.path: p for p in found.pairs}
    moved = {p.removed.path for p in pairs.values()}
    # A pair is one entry, at its added path; the removed path is not listed on its own.
    entries = [(status, path) for status, path in listing if not (status == "D" and path in moved)]
    blocks: list[str] = []
    used = size("\n\n".join(lines))
    over = False
    for index, (status, path) in enumerate(entries):
        if not over:
            if status == "A" and path in pairs:
                document = paired(pairs[path], marks)
                if document.error is not None:
                    annotate(f"Pilcrow could not compare {shown(pairs[path].removed.path)} with {shown(path)}: "
                             f"{document.error}")
            elif status == "A":
                document = Document(path, "added")
            elif status == "D":
                document = Document(path, "removed")
            else:
                document = compare(root, path, fork, head, marks)
                if document.error is not None:
                    annotate(f"Pilcrow could not read {shown(path)}: {document.error}")
            text = block(document, mode, short_base, short_head)
            cost = size(text) + 2
            if used + cost <= BUDGET:
                blocks.append(text)
                used += cost
                continue
            over = True
        text = f"- {code(shown(path))} — {OMITTED}"
        cost = size(text) + 2
        if used + cost > LIMIT:
            blocks.append(f"- {len(entries) - index} more changed documents not listed: summary size limit")
            break
        blocks.append(text)
        used += cost
    if over:
        annotate("Pilcrow summary: some reports were omitted to stay under the job summary size limit.")
    # Outline lines form one list; full reports are separate blocks.
    return "\n\n".join([*lines, ("\n\n" if mode == "full" else "\n").join(blocks)]) + "\n"


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="python -m pilcrow.summary",
                                     description="Write the Pilcrow Action's job summary (internal).")
    parser.add_argument("--base", required=True, help="the revision to compare from; the new side is HEAD")
    parser.add_argument("--root", default=".", help="document repository root (default: current directory)")
    parser.add_argument("--mode", choices=MODES, required=True)
    parser.add_argument("--word-diff", action="store_true",
                        help="in full mode, mark the changed words of replaced prose lines that pair up")
    parser.add_argument("--output", type=Path, required=True, help="the Markdown file to write")
    parser.add_argument("--no-renames", action="store_true",
                        help="list removed and added documents without pairing them (for tests; not an Action input)")
    # A piped stdout on Windows uses the ANSI code page; escape what it cannot encode, as the CLI does.
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="backslashreplace")
    args = parser.parse_args(argv)
    root = Path(os.path.abspath(args.root))
    if not root.is_dir():
        content = problem(f"--root is not an existing directory: {code(args.root)}",
                          f"--root is not an existing directory: {args.root}")
    else:
        content = summarize(root, args.base, args.mode, args.root, args.word_diff, not args.no_renames)
    try:
        args.output.write_text(content, encoding="utf-8", errors="backslashreplace", newline="\n")
    except OSError as exc:
        print(f"error: {args.output}: {exc}", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
