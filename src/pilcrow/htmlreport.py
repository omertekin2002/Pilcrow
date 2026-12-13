"""The review report as one self-contained HTML document (``review --format html``).

It renders ``review.Report`` objects directly, with the headings, sections, lines,
warnings and closing sentence the text and Markdown reports print, and the conflict
reports (``review.Conflict`` and ``review.PartialConflict``) built from them. Every string that
comes from a document or the command line is escaped, and only class names Pilcrow
chose itself sit in attributes. The page loads nothing, runs nothing, and carries a
Content-Security-Policy that forbids both, so it can be opened or mailed as it is.
Output is deterministic: no timestamps, no generated IDs.

Not named ``html``, so it never shadows the standard library inside the package.
"""

from __future__ import annotations

import html
import re
from collections.abc import Iterable

from .review import (
    CAVEAT,
    CLOSING,
    COVERAGE,
    OURS,
    ROLES,
    THEIRS,
    Conflict,
    PartialConflict,
    Report,
    Section,
    both_sides,
    operation_line,
    stage_names,
)

Operation = tuple[str, str | None] | None  # the operation in progress and the commit it applies, if any

# A --word-diff line's marks. ``word_marks`` never marks a line that already holds one of
# ``review.MARKS``, so the first closing bracket after an opening one is always its own.
WORD_MARK = re.compile(r"\[-(.*?)-\]|\{\+(.*?)\+\}", re.DOTALL)
# What a diff line's or list line's leading marker means, as a class name.
KINDS = {"-": "del", "+": "add", "~": "mod", "@": "hunk", "…": "note"}

STYLE = """
:root { color-scheme: light dark; --fg: #1f2328; --bg: #ffffff; --muted: #59636e; --line: #d1d9e0;
  --code: #f6f8fa; --del: #ffebe9; --del-fg: #82071e; --add: #dafbe1; --add-fg: #116329;
  --mod: #fff8c5; --hunk: #ddf4ff; --hunk-fg: #0550ae; }
@media (prefers-color-scheme: dark) {
  :root { --fg: #e6edf3; --bg: #0d1117; --muted: #9198a1; --line: #3d444d; --code: #151b23;
    --del: #3c1618; --del-fg: #ffa198; --add: #12261e; --add-fg: #7ee787; --mod: #2e2a12;
    --hunk: #0c2d6b; --hunk-fg: #a5d6ff; }
}
* { box-sizing: border-box; }
body { margin: 0 auto; max-width: 70rem; padding: 16px; background: var(--bg); color: var(--fg);
  font: 16px/1.5 system-ui, -apple-system, "Segoe UI", sans-serif; overflow-wrap: anywhere; }
section.doc { border-top: 1px solid var(--line); padding-top: 8px; margin-bottom: 24px; }
section.doc:first-child { border-top: none; }
h2 { font-size: 1.25rem; margin: 8px 0; }
h3 { font-size: 1rem; margin: 16px 0 4px; }
h4 { font-size: 0.9375rem; margin: 12px 0 4px; }
section.side { border-left: 3px solid var(--line); padding-left: 12px; margin-top: 16px; }
code, pre { font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; font-size: 0.875rem; }
code { background: var(--code); border-radius: 4px; padding: 0 4px; }
pre { background: var(--code); border: 1px solid var(--line); border-radius: 6px; padding: 8px 0;
  margin: 4px 0; white-space: pre-wrap; overflow-x: auto; }
pre .ln { display: block; padding: 0 8px; }
.del { background: var(--del); color: var(--del-fg); }
.add { background: var(--add); color: var(--add-fg); }
.mod { background: var(--mod); }
.hunk { background: var(--hunk); color: var(--hunk-fg); }
.file, .note, p.closing { color: var(--muted); }
del { background: var(--del); color: var(--del-fg); }
ins { background: var(--add); color: var(--add-fg); text-decoration: underline; }
.b { opacity: 0.6; }
ul { padding-left: 1.25rem; margin: 4px 0; }
li { white-space: pre-wrap; margin: 2px 0; }
.mk { font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace; font-weight: bold;
  padding: 0 4px; border-radius: 4px; }
.mk.del, .mk.add, .mk.mod { background: none; }
"""


def esc(value: str) -> str:
    return html.escape(value, quote=True)


def marked(line: str) -> str:
    """A --word-diff line with its [-…-] and {+…+} marks as ``<del>`` and ``<ins>``, their brackets
    kept as text so the line reads the same without styles; ⟨U+XXXX⟩ stays literal."""
    parts: list[str] = []
    last = 0
    for found in WORD_MARK.finditer(line):
        parts.append(esc(line[last:found.start()]))
        if found[1] is not None:
            parts.append(f'<del><span class="b">[-</span>{esc(found[1])}<span class="b">-]</span></del>')
        else:
            parts.append(f'<ins><span class="b">{{+</span>{esc(found[2])}<span class="b">+}}</span></ins>')
        last = found.end()
    parts.append(esc(line[last:]))
    return "".join(parts)


def diff(lines: Iterable[str], headers: bool = False) -> str:
    """Diff lines in a ``<pre>``, one element per line, classed by their visible -/+/~/@@ prefix.
    With ``headers``, the first two lines are the ``--- OLD``/``+++ NEW`` file header."""
    rows = []
    for n, line in enumerate(lines):
        kind = "file" if headers and n < 2 else KINDS.get(line[:1], "ctx")
        rows.append(f'<span class="ln {kind}">{marked(line) if kind == "mod" else esc(line)}\n</span>')
    return f'<pre class="diff">{"".join(rows)}</pre>'


def item(line: str) -> str:
    """One text-format section line as list-item content, its -/~/+ marker kept visible."""
    if line[:2] in ("- ", "~ ", "+ "):
        return f'<span class="mk {KINDS[line[0]]}">{esc(line[0])}</span> {esc(line[2:])}'
    return esc(line)


def section(found: Section, level: int = 3) -> str:
    """A report section as a titled list, its title an ``<h{level}>``; in a nested section, the
    indented lines under a line are a diff inside its list item, as in the Markdown report."""
    items: list[tuple[str, list[str]]] = []
    for line in found.lines:
        if found.nested and line.startswith("  ") and items:
            items[-1][1].append(line[2:])
        else:
            items.append((line, []))
    rows = [f"<li>{item(line)}{diff(under) if under else ''}</li>" for line, under in items]
    return f"<h{level}>{esc(found.title)}</h{level}>\n<ul>\n" + "\n".join(rows) + "\n</ul>"


def names(old: str, new: str) -> str:
    return f"<code>{esc(old)}</code> → <code>{esc(new)}</code>"


def entry(heading: str, body: Iterable[str] = ()) -> str:
    """One document's part of the page: its heading (HTML, already escaped) and body blocks."""
    return "\n".join(['<section class="doc">', f"<h2>{heading}</h2>", *body, "</section>"])


def review_blocks(found: Report, level: int = 3) -> list[str]:
    """A review's blocks after its heading: the prose diff, the sections, then the coverage
    warnings and closing sentence, with ``<h{level}>`` titles."""
    blocks = []
    if found.diff:
        blocks += [f"<h{level}>Prose</h{level}>", diff(found.diff, headers=True)]
    else:
        blocks.append("<p>Prose: no changes</p>")
    blocks += [section(s, level) for s in found.sections]
    if found.changed:
        if found.warnings:
            blocks += [f"<h{level}>{esc(COVERAGE)}</h{level}>",
                       "<ul>\n" + "\n".join(f"<li>{esc(w)}</li>" for w in found.warnings) + "\n</ul>"]
        blocks.append(f'<p class="closing">{esc(CLOSING)}</p>')
    else:
        blocks.append(f'<p class="closing">{esc(CAVEAT)}</p>')
    return blocks


def report(found: Report, old: str, new: str, note: str | None = None) -> str:
    """A document's whole review, headed "Review: OLD → NEW", with ``note`` (text) in parentheses."""
    return entry(f"Review: {names(old, new)}" + (f" ({esc(note)})" if note is not None else ""),
                 review_blocks(found))


def side(found: Report, label: str, path: str) -> str:
    """One side's review inside a conflict's part, headed "LABEL: PATH" one level below it."""
    return "\n".join(['<section class="side">', f"<h3>{esc(label)}: <code>{esc(path)}</code></h3>",
                      *review_blocks(found, 4), "</section>"])


def header(path: str, stages: Iterable[int], operation: Operation) -> list[str]:
    """A conflict part's heading and first paragraphs: the stages present, then the operation, if any."""
    doing = operation_line(operation)
    return [f"<h2>Conflict: <code>{esc(path)}</code></h2>", f"<p>{esc(f'Stages: {stage_names(stages)}')}</p>",
            *([f"<p>{esc(doing)}</p>"] if doing else [])]


def summary(line: str) -> str:
    """One of a conflict's summary sentences; the closing caveat is set apart as in a review."""
    return f'<p class="closing">{esc(line)}</p>' if line == CLOSING else f"<p>{esc(line)}</p>"


def conflict(found: Conflict, path: str, operation: Operation = None) -> str:
    """A three-way conflict's part of the page: the header, the prose lines both sides changed (or
    that none were), the metadata both changed, the caveat, then each side's review."""
    blocks = header(path, ROLES, operation)
    if found.overlaps:
        blocks += ["<h3>Both sides changed</h3>", diff(found.overlaps)]
    blocks += [summary(line) for line in both_sides(found)]
    blocks += [side(found.ours, OURS, path), side(found.theirs, THEIRS, path)]
    return "\n".join(['<section class="doc">', *blocks, "</section>"])


def partial(found: PartialConflict, path: str, operation: Operation = None) -> str:
    """A modify/delete or add/add conflict's part of the page: the header, what happened to the
    document, the caveat, then the one review."""
    blocks = [*header(path, found.stages, operation), summary(found.note), summary(CLOSING),
              side(found.report, found.title, path)]
    return "\n".join(['<section class="doc">', *blocks, "</section>"])


def message(text: str) -> str:
    """A page-level sentence, such as "No DOCX documents changed."."""
    return f"<p>{esc(text)}</p>"


def document(title: str, fragments: Iterable[str]) -> str:
    """The complete page around ``fragments`` (from ``report``, ``conflict``, ``partial``, ``entry``
    or ``message``)."""
    return "\n".join([
        "<!DOCTYPE html>",
        '<html lang="en">',
        "<head>",
        '<meta charset="utf-8">',
        "<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; style-src 'unsafe-inline'\">",
        '<meta name="viewport" content="width=device-width, initial-scale=1">',
        f"<title>{esc(title)}</title>",
        f"<style>{STYLE}</style>",
        "</head>",
        "<body>",
        *fragments,
        "</body>",
        "</html>",
    ]) + "\n"
