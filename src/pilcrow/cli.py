"""Refresh files only. Git mutations intentionally do not exist here."""

import argparse
import functools
import os
import sys
from collections.abc import Callable, Sequence
from pathlib import Path

from . import __version__, htmlreport
from .extract import MAX_PACKAGE_BYTES, DocumentError, Extraction, extract
from .files import (
    OUTPUT,
    TEXTCONV_CONFIG,
    blob_ids,
    blob_location,
    changed,
    companions,
    compare_trees,
    conflict_stages,
    conflicted,
    eligible,
    fold,
    git_output,
    head_files,
    holds,
    in_progress,
    index_entries,
    index_files,
    linked,
    merge_base,
    no_symlinks,
    orphaned,
    read_blob,
    read_object,
    remove_if_held,
    resolve,
    revision_blob,
    select,
    setup,
    split_range,
    stage_name,
    staged,
    unmerged_problem,
    write_if_changed,
)
from .renames import IDENTICAL, LIKELY, Pair, Pairing, evidence, heading, listed
from .review import (
    FORMATS,
    build,
    build_conflict,
    build_partial,
    code,
    conflict_markdown,
    conflict_text,
    escape,
    markdown,
    partial_markdown,
    partial_text,
    text,
)


def parser() -> argparse.ArgumentParser:
    result = argparse.ArgumentParser(description="Generate readable DOCX companions for GitHub Desktop.")
    result.add_argument("--version", action="version", version=__version__)
    commands = result.add_subparsers(dest="command", required=True)
    for name in ("export", "check"):
        command = commands.add_parser(name, help="refresh companions" if name == "export" else "read-only freshness check")
        command.add_argument("paths", nargs="*", help="DOCX paths, relative to current directory")
        command.add_argument("--root", type=Path, default=Path.cwd(), help="scope and output root (default: current directory)")
        command.add_argument("--all", action="store_true", help="discover DOCX files recursively within --root")
        if name == "export":
            command.add_argument("--staged", action="store_true",
                                 help="export each DOCX staged (added or modified) within --root from its staged "
                                      "version, as a pre-commit hook, and remove the companions of each DOCX the "
                                      "commit deletes or renames when Git holds their exact bytes; exit 1 until "
                                      "the index holds exactly the companions the commit needs. Never stages anything")
            command.set_defaults(usage_error=command.error)
    command = commands.add_parser("setup", help="opt in to LF text and conservative merge rules in .gitattributes")
    command.add_argument("--root", type=Path, default=Path.cwd())
    command.add_argument("--textconv", action="store_true",
                         help="also mark DOCX files diff=pilcrow so git diff can show their prose (needs a one-time git config)")
    command = commands.add_parser("textconv", help="print one DOCX's prose to stdout (a Git textconv driver)")
    command.add_argument("path", type=Path, help="any DOCX file, such as the temporary file Git passes")
    command = commands.add_parser(
        "review", help="describe prose and review changes between two DOCX files in words (read-only)",
        usage="%(prog)s [--format {text,markdown,html}] [--word-diff] OLD NEW\n"
              "       %(prog)s [--format {text,markdown,html}] [--word-diff] [--no-renames] OLD_DIR NEW_DIR\n"
              "       %(prog)s [--format {text,markdown,html}] [--word-diff] --rev REV [--rev REV] PATH\n"
              "       %(prog)s [--format {text,markdown,html}] [--word-diff] [--merge-base] [--no-renames] [--root ROOT] "
              "--rev REV [--rev REV] --all\n"
              "       %(prog)s [--format {text,markdown,html}] [--word-diff] --conflict PATH\n"
              "       %(prog)s [--format {text,markdown,html}] [--word-diff] [--root ROOT] --conflict --all",
        description="Compare OLD with NEW; or every DOCX that differs between the folders OLD_DIR and NEW_DIR, "
                    "read from disk with no Git, as with --all; or PATH at REV with the PATH in the work tree; "
                    "or PATH at the first REV with PATH at the second, without reading the work tree. "
                    "One --rev may instead be a Git range, as in git diff: A..B compares A with B, and "
                    "A...B compares the merge base of A and B with B; an empty side means HEAD. "
                    "With --all, review every DOCX within --root that differs between the two sides. "
                    "With --conflict, review a DOCX that Git left conflicted: what each side changed from the "
                    "base, and which prose lines both sides changed, read from the index; with --conflict --all, "
                    "every conflicted DOCX within --root.")
    command.add_argument("paths", type=Path, nargs="*", metavar="PATH",
                         help="OLD and NEW (any DOCX files, such as the temporary ones git difftool passes, "
                              "or two folders), or with --rev one DOCX path relative to the current directory")
    command.add_argument("--rev", action="append", default=[], metavar="REV",
                         help="read PATH as committed at this Git revision; give it once or twice, as in git diff, "
                              "or once as a range: A..B (A to B) or A...B (from the merge base of A and B to B), "
                              "where an empty side means HEAD, so A.. is A..HEAD")
    command.add_argument("--all", action="store_true",
                         help="with --rev and no PATH: review every DOCX within --root that differs, in path order, "
                              "listing added and removed documents in one line each; a removed and an added document "
                              "with the same content are one Renamed line, and a pair whose body prose is clearly "
                              "the most alike is compared as a likely rename (see --no-renames); against "
                              "the work tree, a document Git left conflicted is one line, not compared. "
                              "With --conflict: review every conflicted DOCX within --root")
    command.add_argument("--merge-base", action="store_true",
                         help="with --all: compare from the merge base of the first REV and the second (or HEAD), "
                              "as git diff --merge-base does; with a range, A..B --merge-base is A...B")
    command.add_argument("--no-renames", action="store_true",
                         help="with --rev ... --all or two folders: never pair a removed document with an added "
                              "one; list both as removed and added")
    command.add_argument("--root", type=Path, default=None,
                         help="with --all or --conflict --all: the scope to review (default: current directory)")
    command.add_argument("--conflict", action="store_true",
                         help="review PATH, a DOCX a merge, rebase or cherry-pick left conflicted: read the base "
                              "(stage 1), ours (stage 2) and theirs (stage 3) from the index, list the prose lines "
                              "both sides changed, and print a report for each side (read-only). When one side "
                              "deleted it (modify/delete), print the other side's report and name the deleting side; "
                              "when both sides added it (add/add, no base), compare ours with theirs. "
                              "With --all instead of PATH, report every conflicted DOCX within --root, in path order")
    command.add_argument("--format", choices=FORMATS, default="text",
                         help="text (the default); markdown, for pasting into a pull request, issue or chat; or "
                              "html, one self-contained page to open in a browser or send by email (redirect it "
                              "to a file: > review.html)")
    command.add_argument("--word-diff", action="store_true",
                         help="print a changed sentence once, after '~ ', with removed words as [-...-] and added "
                              "words as {+...+}. Sentences pair in order only within a replaced block with as many "
                              "new lines as old, when at least half of each pair's words match; a block that does "
                              "not pair, or has a line over 200 words or already containing a mark, is shown as "
                              "whole - and + lines, as without this flag")
    command.set_defaults(usage_error=command.error)  # report usage errors with the review usage
    return result


def textconv(path: Path) -> int:
    """Print exactly the bytes of the prose companion; never write files.

    Git passes temporary copies of old revisions with arbitrary names outside
    any repository, so no scope, discovery, extension, or symlink rules apply.
    """
    try:
        result = extract(path)
    except (OSError, DocumentError) as exc:
        print(f"error: {path}: {exc}", file=sys.stderr)
        return 2
    for warning in result.metadata["warnings"]:
        print(f"warning: {path}: {warning}", file=sys.stderr)
    # Raw UTF-8 bytes, not the console encoding, so output is identical on Windows.
    sys.stdout.buffer.write(result.outputs()[".prose.md"])
    sys.stdout.buffer.flush()
    return 0


def review_command(paths: list[Path], revisions: list[str], output: str = "text", marks: bool = False,
                   fork: bool = False, spelling: str | None = None) -> int:
    """Print a report of what changed from the old side to the new one; never write files.

    Each side is a DOCX file, or with ``--rev`` the DOCX blob committed at a
    revision, read with read-only Git plumbing. Like textconv, no scope,
    discovery, extension, or symlink rules apply, because git difftool passes
    temporary copies with arbitrary names. Exit codes follow diff: 0 no
    supported differences, 1 differences reported, 2 an input failed. ``output``
    chooses the format; it changes how the report is printed, never what it says.
    ``marks`` (``--word-diff``) marks the changed words of replaced prose lines that pair up.

    ``spelling`` is the Git range the two revisions came from, if any. Then both
    sides are resolved to commits first, in the repository that holds PATH, and
    read by commit ID; with ``fork`` the old side is their merge base.
    """
    sides: list[tuple[str, Path | Callable[[], bytes]]]  # a file, or how to read a committed blob
    if spelling is not None:
        (path,) = paths
        try:
            directory, name = blob_location(path)
            commits, names = sides_of(directory, revisions, fork, spelling)
        except ValueError as exc:  # Git missing, not a repository, or a bad side
            print(f"error: {exc}", file=sys.stderr)
            return 2
        sides = [(f"{shown}:{path}", functools.partial(read_blob, directory, commit, name, MAX_PACKAGE_BYTES, shown))
                 for commit, shown in zip(commits, names, strict=True)]
    elif revisions:
        (path,) = paths
        sides = [(f"{rev}:{path}", functools.partial(revision_blob, path, rev, MAX_PACKAGE_BYTES))
                 for rev in revisions]
        if len(sides) == 1:
            sides.append((str(path), path))
    else:
        sides = [(str(path), path) for path in paths]
    results = []
    for label, source in sides:
        try:
            results.append(extract(source if isinstance(source, Path) else source()))
        except (OSError, ValueError) as exc:  # DocumentError is a ValueError
            print(f"error: {label}: {exc}", file=sys.stderr)
    if len(results) != 2:
        return 2  # no partial report
    report = build(results[0], results[1], marks)
    old, new = sides[0][0], sides[1][0]
    if output == "html":
        write(htmlreport.document(f"Review: {old} → {new}", [htmlreport.report(report, old, new)]))
    else:
        write(markdown(report, old, new) if output == "markdown" else f"Review: {old} → {new}\n\n{text(report)}")
    return 1 if report.changed else 0


def conflict_command(path: Path, output: str = "text", marks: bool = False) -> int:
    """Print a report of one conflicted DOCX, read from the index; never write files.

    The stages present, of 1 (base), 2 (ours) and 3 (theirs), are read with
    read-only Git plumbing, so the work-tree copy, which may be missing or hold
    conflict junk, is not read. All three give a three-way report; the base and
    one side (modify/delete) give that side's report against the base; both
    sides without a base (add/add) give ours → theirs. Exit codes as for
    ``review``: 2 when the path is not unmerged, only one stage is left, a stage
    is not a file or cannot be read, or the path is not in a repository; 1 when
    a report shows a change or one side deleted the document; 0 otherwise.
    """
    try:
        directory, stages = conflict_stages(path)
        problem = unmerged_problem(path, stages)
        if problem is not None:
            raise ValueError(problem)
        operation = in_progress(directory)
    except ValueError as exc:  # Git missing, not a repository, or not a supported conflict
        print(f"error: {exc}", file=sys.stderr)
        return 2
    printed, status = conflict_report(directory, stages, str(path), operation, output, marks)
    if printed is not None:
        write(htmlreport.document(f"Conflict: {path}", [printed]) if output == "html" else printed)
    return status


def conflict_report(directory: Path, stages: dict[int, tuple[str, str]], shown: str,
                    operation: tuple[str, str | None] | None, output: str = "text",
                    marks: bool = False, problems: list[tuple[str, str]] | None = None) -> tuple[str | None, int]:
    """The report of one conflicted DOCX whose ``stages`` can be reviewed, and its exit status.

    Each stage is read from the repository holding ``directory``; one that
    cannot be read is an error on stderr naming ``shown``, and then there is no
    report (None) and the status is 2. Each such error's label and reason are
    also appended to ``problems``, if given. Otherwise the status is 1 when the report
    shows a change or one side deleted the document, and 0 when it does not.
    With ``output`` ``html``, the report is the document's part of a page, not a page.
    """
    results = {}
    for stage in sorted(stages):
        label = f"{shown}, {stage_name(stage)}"
        try:
            results[stage] = extract(read_object(directory, stages[stage][1], MAX_PACKAGE_BYTES, f"stage {stage}"))
        except (OSError, ValueError) as exc:  # DocumentError is a ValueError
            print(f"error: {label}: {exc}", file=sys.stderr)
            if problems is not None:
                problems.append((label, str(exc)))
    if len(results) != len(stages):
        return None, 2  # no partial report
    if len(results) == 2:  # modify/delete or add/add
        partial = build_partial(results, marks)
        render_partial = {"markdown": partial_markdown, "html": htmlreport.partial}.get(output, partial_text)
        return render_partial(partial, shown, operation), 1 if partial.changed else 0
    conflict = build_conflict(results[1], results[2], results[3], marks)
    render = {"markdown": conflict_markdown, "html": htmlreport.conflict}.get(output, conflict_text)
    return render(conflict, shown, operation), 1 if conflict.changed else 0


def conflict_all(root: Path, output: str = "text", marks: bool = False) -> int:
    """Print a report of every conflicted DOCX within ``root``, read from the index; never write files.

    Each eligible DOCX with unmerged index entries gets the report
    ``conflict_command`` prints for it, in path order, named by its path in the
    repository and separated by a blank line. A path whose stages are all
    symlinks is skipped with a note; one that cannot be reviewed is an error on
    stderr and the others are still reported. It also gets an entry of its own
    in the report, at its place in path order, naming it and why (``failures``),
    so a report read without the terminal never leaves it out. Exit codes: 2 if
    any document could not be reviewed, or Git or the repository failed, else 1
    if any report shows a change or a side deleted a document, else 0.

    With ``output`` ``html``, the reports are gathered and printed at the end as
    one page, which says so when there is nothing to report.
    """
    try:
        if not root.is_dir():
            raise ValueError(f"--root is not an existing directory: {root}")
        links: list[str] = []
        listing = conflicted(root, links)
        prefix = os.fsdecode((git_output(root, "rev-parse", "--show-prefix") or b"").rstrip(b"\n"))
        operation = in_progress(root) if listing else None
    except ValueError as exc:  # Git missing, not a repository, or a failed listing
        print(f"error: {exc}", file=sys.stderr)
        return 2
    for path in links:
        skipped(prefix + path)
    if not listing:
        write(htmlreport.document(CONFLICTS, [htmlreport.message(NO_CONFLICTS)]) if output == "html"
              else f"{NO_CONFLICTS}\n")
        return 0
    status = 0
    first = True
    pages: list[str] = []  # with html, each document's part of the page
    for path, stages in listing:
        name = prefix + path
        problems: list[tuple[str, str]] = []
        problem = unmerged_problem(name, stages)
        if problem is not None:
            print(f"error: {problem}", file=sys.stderr)
            problems.append((name, problem.removeprefix(f"{name}: ")))
            printed, result = None, 2
        else:
            try:
                printed, result = conflict_report(root, stages, name, operation, output, marks, problems)
            except Exception as exc:  # not only DocumentError: one document must never stop the others
                reason = str(exc) or type(exc).__name__
                print(f"error: {name}: {reason}", file=sys.stderr)
                problems.append((name, reason))
                printed, result = None, 2
        status = max(status, result)
        if printed is None:
            printed = failures(REVIEW_FAILED, problems, output)
        if output == "html":
            pages.append(printed)
        else:
            write(printed if first else f"\n{printed}")
        first = False
    if output == "html":
        write(htmlreport.document(CONFLICTS, pages))
    return status


def sides_of(directory: Path, revisions: list[str], fork: bool,
             spelling: str | None = None) -> tuple[list[str], list[str]]:
    """The commit ID each revision names in ``directory``, and how to name each side in a report.

    With ``fork``, the old side is the merge base of the first revision and the
    second (or ``HEAD``), named by its short ID. ``spelling``, the range the
    revisions came from, if any, is quoted in errors about a side. Raises
    ValueError for a bad revision or no common ancestor.
    """
    context = "" if spelling is None else f" (in {spelling!r})"
    commits: list[str] = []
    for revision in revisions:
        if revision.startswith("-"):
            raise ValueError(f'{revision}: a revision must not start with "-"{context}')
        commit = resolve(directory, revision)
        if commit is None:
            raise ValueError(f"unknown revision {revision!r}{context}")
        commits.append(commit)
    names = list(revisions)
    if fork:
        other, label = (commits[1], revisions[1]) if len(commits) == 2 else (resolve(directory, "HEAD"), "HEAD")
        if other is None:
            raise ValueError("HEAD names no commit in this repository")
        base = merge_base(directory, commits[0], other)
        if base is None:
            raise ValueError(f"{revisions[0]} and {label} have no common ancestor{context}")
        commits[0] = base
        names[0] = (git_output(directory, "rev-parse", "--short", base) or b"").decode("ascii").strip() or base
    return commits, names


def write(text: str) -> None:
    # Raw UTF-8 bytes, not the console encoding, so output is identical on Windows.
    sys.stdout.buffer.write(text.encode("utf-8", "backslashreplace"))
    sys.stdout.buffer.flush()


def skipped(name: str) -> None:
    """Note on stderr that ``--all`` left out a symlink named like a DOCX; it does not change the exit status."""
    print(f"note: skipped {name}: symlinks are not followed", file=sys.stderr)


CONFLICT_HINT = "pilcrow review --conflict --all"
NO_CHANGES = "No DOCX documents changed."
CONFLICTS = "Conflicted DOCX documents"  # the title of a --conflict --all page
NO_CONFLICTS = "No conflicted DOCX documents."
# How a multi-document report names a side it could not read, or a conflict it could not review.
READ_FAILED = "Could not be read"
REVIEW_FAILED = "Could not be reviewed"


def failures(kind: str, problems: Sequence[tuple[str, str]], output: str = "text") -> str:
    """A multi-document report's entry for a document that could not be read or reviewed.

    Each of ``problems`` is the label and reason of one error printed on stderr;
    each becomes a line ``KIND: LABEL: REASON`` (text), a ``## KIND: `LABEL` ``
    heading with the reason under it (Markdown), or a ``section.doc`` part of
    the page (html), with every string escaped as document text is.
    """
    if output == "html":
        return "\n".join(htmlreport.entry(f"{kind}: <code>{htmlreport.esc(label)}</code>", [htmlreport.message(reason)])
                         for label, reason in problems)
    if output == "markdown":
        return "\n".join(f"## {kind}: {code(label)}\n\n{escape(reason)}\n" for label, reason in problems)
    return "".join(f"{kind}: {label}: {reason}\n" for label, reason in problems)


def likely_renames(root: Path, listing: list[tuple[str, str]], ids: dict[str, str], old: Callable[[str], Extraction],
                   new: Callable[[str], Extraction], worktree: bool) -> Pairing | None:
    """Pair the removed and added documents of a ``review --all`` listing (see ``renames.listed``), or None.

    ``old`` reads a removed document and ``new`` an added one. When the new
    side is the ``worktree``, the added files are hashed for their blob IDs in
    one Git process. Without both a removed and an added document nothing is
    read and the result is None.
    """
    added = [path for letter, path in listing if letter == "A"]
    if worktree and added and any(letter == "D" for letter, _ in listing):  # only if listed() will pair
        ids = {**ids, **blob_ids(root, added)}
    return listed(listing, ids, old, new)


def review_all(revisions: list[str], root: Path, output: str = "text", marks: bool = False,
               fork: bool = False, spelling: str | None = None, renames: bool = True) -> int:
    """Review every eligible DOCX within ``root`` that differs between two sides; never write files.

    The old side is the first revision, or with ``fork`` its merge base with the
    second revision (or ``HEAD``). The new side is the second revision, or the
    work tree, where untracked documents that are not ignored count as added.
    Documents print in path order, named by their path in the repository. An
    added or removed document is one line; a document that cannot be read is an
    error on stderr and the others are still reported. Against the work tree, a
    document with unmerged index entries is one line naming it conflicted, not
    compared, since the work-tree copy of a binary conflict is only one side.
    With ``renames``, a removed and an added document that ``renames.pair``
    pairs print as one entry at the added path: a Renamed line for an identical
    file, or a review of the two compared as a likely rename. A document that
    cannot be read for pairing stays added or removed, with a note on stderr.
    Exit codes: 2 if any revision or document could not be read, else 1 if any
    document changed, was added, was removed, was paired or is conflicted, else 0.
    ``spelling`` is the Git range the revisions came from, if any, quoted in
    errors about a side.
    """
    try:
        if not root.is_dir():
            raise ValueError(f"--root is not an existing directory: {root}")
        commits, names = sides_of(root, revisions, fork, spelling)
        head = commits[1] if len(commits) == 2 else None
        links: list[str] = []
        ids: dict[str, str] = {}
        listing = changed(root, commits[0], head, links, ids)
        if head is None:  # the work tree: a conflicted document is listed as such, never compared
            linked_conflicts: list[str] = []  # stages all symlinks: no document on any side
            conflicts = {path for path, _ in conflicted(root, linked_conflicts)}
            hidden = conflicts.union(linked_conflicts)
            listing = sorted([(letter, path) for letter, path in listing if path not in hidden]
                             + [("C", path) for path in conflicts], key=lambda entry: entry[1])
            links[:] = sorted(set(links).union(linked_conflicts))
        # Paths in the listing are relative to the root; name them by their path in the repository.
        prefix = os.fsdecode((git_output(root, "rev-parse", "--show-prefix") or b"").rstrip(b"\n"))
    except ValueError as exc:  # Git missing, not a repository, a bad revision, or a failed listing
        print(f"error: {exc}", file=sys.stderr)
        return 2
    for path in links:
        skipped(prefix + path)
    title = f"Review: {names[0]} → {names[1] if head is not None else 'work tree'}"
    if not listing:
        write(htmlreport.document(title, [htmlreport.message(NO_CHANGES)]) if output == "html" else f"{NO_CHANGES}\n")
        return 0

    def committed(commit: str, path: str) -> Extraction:
        # From the repository that listed the path, even if a nested one now sits on it.
        return extract(read_blob(root, commit, path, MAX_PACKAGE_BYTES))

    def worktree(path: str) -> Extraction:
        source = root / path
        no_symlinks(source, root)
        return extract(source)

    old = functools.partial(committed, commits[0])
    new = worktree if head is None else functools.partial(committed, head)
    pairing = likely_renames(root, listing, ids, old, new, head is None) if renames else None
    return report_listing(listing, pairing, lambda path: f"{names[0]}:{prefix}{path}",
                          (lambda path: prefix + path) if head is None else (lambda path: f"{names[1]}:{prefix}{path}"),
                          old, new, output, marks, title)


def report_listing(listing: list[tuple[str, str]], pairing: Pairing | None, old_label: Callable[[str], str],
                   new_label: Callable[[str], str], old: Callable[[str], Extraction], new: Callable[[str], Extraction],
                   output: str = "text", marks: bool = False, title: str = "Review") -> int:
    """Print one entry per document of a non-empty listing, in its order, and return the exit status.

    ``listing`` holds ``(letter, path)`` entries as ``files.changed`` lists
    them, plus ``C`` for a conflicted document. ``old_label`` and ``new_label``
    name a path on each side; ``old`` and ``new`` read it from that side, and
    may raise. A removed and an added document that ``pairing`` pairs print as
    one entry at the added path; each candidate it could not read is a note on
    stderr. A document that cannot be read is an error on stderr and the others
    are still reported; it also gets an entry naming each side that failed and
    why (``failures``), at its place in the listing. Exit codes: 2 if any
    document could not be read, else 1 if any document changed, was added, was
    removed, was paired or is conflicted, else 0.

    With ``output`` ``html``, the entries are gathered and printed at the end as
    one page titled ``title``.
    """
    pairs: dict[str, Pair] = {}
    if pairing is not None:
        pairs = {found.added.path: found for found in pairing.pairs}
        for candidate, problem in pairing.unreadable:
            label = (old_label(candidate.path) if ("D", candidate.path) in listing else new_label(candidate.path))
            print(f"note: {label}: not compared as a likely rename: {str(problem) or type(problem).__name__}",
                  file=sys.stderr)
    moved = {found.removed.path for found in pairs.values()}
    status = 0
    first = True
    pages: list[str] = []  # with html, each document's part of the page
    for letter, path in listing:
        old_name, new_name = old_label(path), new_label(path)
        if letter == "D" and path in moved:
            continue  # printed with the added document it pairs with
        if letter == "A" and path in pairs:
            found = pairs[path]
            old_name = old_label(found.removed.path)
            if found.identical and output == "html":
                printed = htmlreport.entry(f"Renamed: {htmlreport.names(old_name, new_name)} ({IDENTICAL})")
            elif found.identical:
                printed = (f"## Renamed: {code(old_name)} → {code(new_name)} ({IDENTICAL})\n" if output == "markdown"
                           else f"Renamed: {old_name} → {new_name} ({IDENTICAL})\n")
            else:
                report = build(found.removed.read(), found.added.read(), marks)
                if output == "html":
                    printed = htmlreport.report(report, old_name, new_name, f"{LIKELY}: {evidence(found)}")
                elif output == "markdown":
                    printed = markdown(report, old_name, new_name, heading(found, old_name, new_name))
                else:
                    printed = f"Review: {old_name} → {new_name} ({LIKELY}: {evidence(found)})\n\n{text(report)}"
            status = max(status, 1)
        elif letter == "C":
            if output == "html":
                printed = htmlreport.entry(f"Conflicted: <code>{htmlreport.esc(new_name)}</code> "
                                           f"(review it with <code>{CONFLICT_HINT}</code>)")
            else:
                printed = (f"- Conflicted: {code(new_name)} (review it with {code(CONFLICT_HINT)})\n"
                           if output == "markdown" else f"Conflicted: {new_name} (review it with {CONFLICT_HINT})\n")
            status = max(status, 1)
        elif letter in ("A", "D"):
            kind, label = ("Added", new_name) if letter == "A" else ("Removed", old_name)
            if output == "html":
                printed = htmlreport.entry(f"{kind}: <code>{htmlreport.esc(label)}</code>")
            else:
                printed = f"## {kind}: {code(label)}\n" if output == "markdown" else f"{kind}: {label}\n"
            status = max(status, 1)
        else:
            results = []
            problems: list[tuple[str, str]] = []
            for label, load in ((old_name, old), (new_name, new)):
                try:
                    results.append(load(path))
                except Exception as exc:  # not only DocumentError: one document must never stop the others
                    reason = str(exc) or type(exc).__name__
                    print(f"error: {label}: {reason}", file=sys.stderr)
                    problems.append((label, reason))
                    status = 2
            if problems:
                printed = failures(READ_FAILED, problems, output)
            else:
                report = build(results[0], results[1], marks)
                if output == "html":
                    printed = htmlreport.report(report, old_name, new_name)
                else:
                    printed = (markdown(report, old_name, new_name) if output == "markdown"
                               else f"Review: {old_name} → {new_name}\n\n{text(report)}")
                if report.changed:
                    status = max(status, 1)
        if output == "html":
            pages.append(printed)
        else:
            write(printed if first else f"\n{printed}")
        first = False
    if output == "html":
        write(htmlreport.document(title, pages))
    return status


def review_folders(old: Path, new: Path, output: str = "text", marks: bool = False, renames: bool = True) -> int:
    """Review every eligible DOCX that differs between the folders ``old`` and ``new``; never write files.

    No Git is used: both trees are walked on the file system (``files.compare_trees``),
    and only documents whose bytes differ are read. Each document is named by
    its folder as given, joined with its path in the folder. The report, rename
    pairing and exit codes are those of ``review --rev ... --all``.
    """
    links: tuple[list[str], list[str]] = ([], [])
    try:
        listing, ids = compare_trees(old, new, links)
    except OSError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2
    for root, found in zip((old, new), links, strict=True):
        for path in found:
            skipped(str(root / path))
    title = f"Review: {old} → {new}"
    if not listing:
        write(htmlreport.document(title, [htmlreport.message(NO_CHANGES)]) if output == "html" else f"{NO_CHANGES}\n")
        return 0

    def read(root: Path, path: str) -> Extraction:
        source = root / path
        no_symlinks(source, root)
        return extract(source)

    load_old, load_new = functools.partial(read, old), functools.partial(read, new)
    pairing = listed(listing, ids, load_old, load_new) if renames else None
    return report_listing(listing, pairing, lambda path: str(old / path), lambda path: str(new / path),
                          load_old, load_new, output, marks, title)


def companion_names(root: Path, path: str) -> list[str]:
    """The ``/``-separated paths, relative to ``root``, of the companions of the DOCX ``path``."""
    return [companion.relative_to(root).as_posix() for companion in companions(root, root / path)]


def staged_deletion(root: Path, path: str, entries: set[str], head: dict[str, str], index: dict[str, str],
                    protected: dict[str, str]) -> int:
    """Remove the companions of ``path``, a DOCX the index deletes, from the work tree where that is safe.

    A companion is removed only when the DOCX is gone from the work tree, the
    companion is a regular file and both ``HEAD`` and the index hold its exact
    bytes. ``protected`` maps each companion of a DOCX the index holds by its
    ``fold``; a companion that is the same file on disk as one of those, as on
    a case-insensitive file system after a case-only rename, is skipped, so the
    new companions are never lost. Returns 1 while the index still holds a
    companion, or one is kept on disk, else 0. Git itself is never changed.
    """
    def aliased(name: str) -> bool:
        other = protected.get(fold(name))
        try:
            return other is not None and os.path.samefile(root / name, root / other)
        except OSError:  # either file is missing: they are not one file
            return False

    names = [name for name in companion_names(root, path) if not aliased(name)]
    if os.path.lexists(root / path):
        # Unstaged with `git rm --cached`: the DOCX stays, and so do its companions.
        held = [name for name in names if name in entries]
        if held:
            print(f"KEEP {path}: {', '.join(held)} still staged, but {path} stays on disk; "
                  f"git rm --cached them, or git add {path}, then commit again")
            return 1
        return 0
    removed: list[str] = []
    kept: list[tuple[str, str]] = []
    for name in names:
        companion = root / name
        if not os.path.lexists(companion):
            if name in entries:  # already removed, but its deletion is not staged yet
                removed.append(name)
            continue
        reason = ("is a symlink" if linked(companion, root) else "is not a regular file" if not companion.is_file()
                  else "is untracked" if name not in entries
                  else remove_if_held(root, name, (head.get(name), index.get(name))))
        if reason is None:
            removed.append(name)
        else:
            kept.append((name, reason))
    if removed:
        print(f"REMOVE {path}: {', '.join(removed)}; git add them and commit again")
    for name, reason in kept:
        print(f"KEEP {path}: {name} {reason}; delete or restore it, then commit again")
    if removed or kept:
        return 1
    if names:
        print(f"DELETED {path}: no companions left to remove")
    return 0


def export_staged(root: Path) -> int:
    """Refresh the companions of every DOCX staged within ``root`` from its staged version; never touch Git.

    Each DOCX the index adds or modifies relative to ``HEAD`` is read from the
    index, not the work tree, so its companions match what is being committed.
    They are written to the work tree as ``export`` writes them, then compared
    with the companions the index holds. For each DOCX the index deletes, the
    old side of a rename included, its companions are removed from the work
    tree where Git holds their exact bytes (``staged_deletion``). Exit codes: 2
    if Git, the index or any document failed, else 1 if any companion was
    written, removed or kept, or the index does not hold exactly the expected
    companions (``git add`` them and commit again), else 0. Nothing is staged,
    and the DOCX and everything under ``.git`` are never written.
    """
    try:
        links: list[str] = []
        deleted: list[str] = []
        listing = staged(root, links, deleted)
        index = index_files(root, OUTPUT) if listing or deleted else {}
        entries: set[str] = set()
        head: dict[str, str] = {}
        protected: dict[str, str] = {}
        if deleted:
            listed = index_entries(root, ".")
            entries = {name for name, *_ in listed if name.startswith(f"{OUTPUT}/")}
            head = head_files(root, OUTPUT)
            protected = {fold(name): name for document, *_ in listed if eligible(Path(document))
                         for name in companion_names(root, document)}
    except ValueError as exc:  # Git missing, not a repository, or an unreadable index
        print(f"error: {exc}", file=sys.stderr)
        return 2
    for path in links:
        skipped(path)
    if not listing and not deleted:
        print("No staged DOCX documents within this scope.")
        return 0
    status = 0
    work: list[tuple[str, str | None]] = sorted([*listing, *((path, None) for path in deleted)])
    for path, oid in work:
        try:
            if oid is None:
                status = max(status, staged_deletion(root, path, entries, head, index, protected))
                continue
            result = extract(read_object(root, oid, MAX_PACKAGE_BYTES, "the index"))
            unstaged: list[str] = []
            for companion, content in zip(companions(root, root / path), result.outputs().values(), strict=True):
                name = companion.relative_to(root).as_posix()
                written = write_if_changed(companion, content, root)
                if written or not holds(root, index.get(name), content):
                    unstaged.append(name)
            if unstaged:
                print(f"STAGE {path}: {', '.join(unstaged)}; git add them and commit again")
                status = max(status, 1)
            else:
                print(f"FRESH {path}: no normalized prose/review changes detected (not a complete document comparison)")
            for warning in result.metadata["warnings"]:
                print(f"warning: {path}: {warning}", file=sys.stderr)
        except (OSError, ValueError, DocumentError) as exc:
            print(f"error: {path}: {exc}", file=sys.stderr)
            status = 2
    return status


def folder_review(args: argparse.Namespace) -> int:
    """Check ``review OLD NEW`` when either is a folder, then review the two folders."""
    old, new = args.paths
    for path, other in ((old, new), (new, old)):
        if not path.is_dir():
            print(f"error: {other} is a folder but {path} is not; give two DOCX files or two folders",
                  file=sys.stderr)
            return 2
    given = [flag for flag, used in (("--rev", args.rev), ("--conflict", args.conflict), ("--all", args.all),
                                     ("--merge-base", args.merge_base), ("--root", args.root is not None)) if used]
    if given:
        args.usage_error(f"two folders are compared as they are on disk; drop {', '.join(given)}")
    try:
        first, second = old.resolve(), new.resolve()
    except (OSError, RuntimeError) as exc:  # RuntimeError: symlink loop before 3.13
        print(f"error: {exc}", file=sys.stderr)
        return 2
    if first == second:
        print(f"error: {old} and {new} are the same folder; give two different folders", file=sys.stderr)
        return 2
    for inner, outer, resolved_inner, resolved_outer in ((old, new, first, second), (new, old, second, first)):
        if resolved_outer in resolved_inner.parents:
            print(f"error: {inner} is inside {outer}; give two folders that do not contain each other",
                  file=sys.stderr)
            return 2
    return review_folders(old, new, args.format, args.word_diff, not args.no_renames)


def main(argv: Sequence[str] | None = None) -> int:
    # A piped stdout on Windows uses the ANSI code page; escape file names it
    # cannot encode, as stderr already does, instead of failing the document.
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(errors="backslashreplace")
    args = parser().parse_args(argv)
    if args.command == "textconv":
        return textconv(args.path)
    if args.command == "review":
        if len(args.paths) == 2 and any(path.is_dir() for path in args.paths):
            return folder_review(args)
        if args.conflict:
            given = [flag for flag, used in (("--rev", args.rev), ("--merge-base", args.merge_base),
                                             ("--no-renames", args.no_renames),
                                             ("--root", args.root is not None and not args.all)) if used]
            if given:
                args.usage_error(f"--conflict reads both sides from the index; drop {', '.join(given)}")
            if args.all:
                if args.paths:
                    args.usage_error("--conflict --all reviews every conflicted DOCX; give no PATH")
                root = Path.cwd() if args.root is None else args.root
                return conflict_all(root.resolve(), args.format, args.word_diff)
            if len(args.paths) != 1:
                args.usage_error(f"--conflict takes one PATH, or --all, not {len(args.paths)}")
            return conflict_command(args.paths[0], args.format, args.word_diff)
        if len(args.rev) > 2:
            args.usage_error("give --rev at most twice")
        revisions, fork, spelling = args.rev, args.merge_base, None
        ranges = [split_range(rev) for rev in args.rev]
        if any(ranges):
            if len(args.rev) > 1:
                args.usage_error("a range already names both sides; give --rev once")
            old, new, symmetric = ranges[0] or ("", "", False)
            spelling = args.rev[0]
            if not (old or new):
                args.usage_error(f"the range {spelling!r} names no revision; give one on at least one side")
            if symmetric and args.merge_base:
                args.usage_error(f"{spelling} already compares from the merge base; drop --merge-base")
            # As in git diff, an empty side is HEAD, so A.. compares with HEAD, not the work tree.
            revisions, fork = [old or "HEAD", new or "HEAD"], symmetric or args.merge_base
        if args.all:
            if args.paths:
                args.usage_error("--all reviews every changed DOCX; give no PATH")
            if not args.rev:
                args.usage_error("--all needs --rev REV, as in git diff")
            root = Path.cwd() if args.root is None else args.root
            return review_all(revisions, root.resolve(), args.format, args.word_diff, fork, spelling,
                              not args.no_renames)
        if args.no_renames:
            args.usage_error("--no-renames needs --rev REV --all, or two folders")
        if args.merge_base:
            args.usage_error("--merge-base needs --all")
        if args.root is not None:
            args.usage_error("--root needs --all")
        if len(args.paths) != (1 if args.rev else 2):
            args.usage_error(f"{'--rev takes one PATH' if args.rev else 'give OLD and NEW, or --rev REV PATH'}, "
                             f"not {len(args.paths)}")
        return review_command(args.paths, revisions, args.format, args.word_diff, fork, spelling)
    root = args.root.resolve()
    if not root.is_dir():
        print(f"error: --root is not an existing directory: {root}", file=sys.stderr)
        return 2
    if args.command == "export" and args.staged:
        if args.paths or args.all:
            args.usage_error("--staged selects the staged DOCX files itself; give no PATH or --all")
        return export_staged(root)
    try:
        if args.command == "setup":
            updated, diff_driver = setup(root, args.textconv)
            print(f"{'Updated' if updated else 'Unchanged'} {root / '.gitattributes'}; review and commit through Git.")
            if diff_driver:
                print("DOCX files are marked diff=pilcrow. Pilcrow does not change Git config; to make git diff show"
                      f" their prose, run once in this repository:\n  {TEXTCONV_CONFIG}\n"
                      "Optionally cache the converted text: git config diff.pilcrow.cachetextconv true")
            return 0
        if bool(args.paths) == args.all:
            raise ValueError("specify DOCX paths OR --all; use --root to choose discovery/output scope")
        links: list[Path] = []
        sources = select(root, args.paths, args.all, links)
        for link in links:
            skipped(link.relative_to(root).as_posix())
        status = 0
        for source in sources:
            label = source.relative_to(root).as_posix()
            try:
                no_symlinks(source, root)
                result = extract(source)
                changed: list[str] = []
                for path, content in zip(companions(root, source), result.outputs().values(), strict=True):
                    no_symlinks(path, root)
                    if args.command == "export":
                        if write_if_changed(path, content, root):
                            changed.append(path.name)
                    elif not path.exists() or path.read_bytes() != content:
                        changed.append(path.name)
                if args.command == "check" and changed:
                    print(f"STALE/MISSING {label}: {', '.join(changed)}; run pilcrow export with the same scope")
                    status = max(status, 1)
                elif changed:
                    print(f"EXPORTED {label}: {', '.join(changed)}")
                else:
                    print(f"FRESH {label}: no normalized prose/review changes detected (not a complete document comparison)")
                for warning in result.metadata["warnings"]:
                    print(f"warning: {label}: {warning}", file=sys.stderr)
            except (OSError, ValueError, DocumentError) as exc:
                print(f"error: {label}: {exc}", file=sys.stderr)
                status = 2
        if args.all:
            for path in orphaned(root):
                print(f"ORPHAN {path.relative_to(root)}: source deleted or renamed; remove this companion manually if intentional", file=sys.stderr)
                status = max(status, 1)
        if not sources:
            print("No DOCX documents selected within this scope.")
        return status
    except (OSError, ValueError) as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
