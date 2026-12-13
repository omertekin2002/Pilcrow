"""The review report as one self-contained HTML document (``review --format html``).

It renders ``review.Report`` objects directly, with the headings, sections, lines,
warnings and closing sentence the text and Markdown reports print. Every string that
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

from .review import CAVEAT, CLOSING, COVERAGE, Report, Section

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


def section(found: Section) -> str:
    """A report section as a titled list; in a nested section, the indented lines under a line
    are a diff inside its list item, as in the Markdown report."""
    items: list[tuple[str, list[str]]] = []
    for line in found.lines:
        if found.nested and line.startswith("  ") and items:
            items[-1][1].append(line[2:])
        else:
            items.append((line, []))
    rows = [f"<li>{item(line)}{diff(under) if under else ''}</li>" for line, under in items]
    return f"<h3>{esc(found.title)}</h3>\n<ul>\n" + "\n".join(rows) + "\n</ul>"


def names(old: str, new: str) -> str:
    return f"<code>{esc(old)}</code> → <code>{esc(new)}</code>"


def entry(heading: str, body: Iterable[str] = ()) -> str:
    """One document's part of the page: its heading (HTML, already escaped) and body blocks."""
    return "\n".join(['<section class="doc">', f"<h2>{heading}</h2>", *body, "</section>"])


def report(found: Report, old: str, new: str, note: str | None = None) -> str:
    """A document's whole review, headed "Review: OLD → NEW", with ``note`` (text) in parentheses."""
    blocks = []
    if found.diff:
        blocks += ["<h3>Prose</h3>", diff(found.diff, headers=True)]
    else:
        blocks.append("<p>Prose: no changes</p>")
    blocks += [section(s) for s in found.sections]
    if found.changed:
        if found.warnings:
            blocks += [f"<h3>{esc(COVERAGE)}</h3>",
                       "<ul>\n" + "\n".join(f"<li>{esc(w)}</li>" for w in found.warnings) + "\n</ul>"]
        blocks.append(f'<p class="closing">{esc(CLOSING)}</p>')
    else:
        blocks.append(f'<p class="closing">{esc(CAVEAT)}</p>')
    return entry(f"Review: {names(old, new)}" + (f" ({esc(note)})" if note is not None else ""), blocks)


def message(text: str) -> str:
    """A page-level sentence, such as "No DOCX documents changed."."""
    return f"<p>{esc(text)}</p>"


def document(title: str, fragments: Iterable[str]) -> str:
    """The complete page around ``fragments`` (from ``report``, ``entry`` or ``message``)."""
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
