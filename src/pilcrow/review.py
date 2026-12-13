"""Describe prose and review-metadata changes between two extractions in words.

Read-only: it compares two in-memory extractions and never touches files or Git.
Entries are matched by content alignment, never by position alone, and a change is
worded as an edit to one entry only when the metadata identifies that entry.
"""

from __future__ import annotations

import bisect
import difflib
import itertools
import json
import re
import unicodedata
from collections import Counter
from collections.abc import Callable, Iterable, Iterator, Sequence
from dataclasses import dataclass
from typing import Any, Literal

from .extract import Extraction
from .marks import COMBINING_MARKS
from .prose import PARAGRAPH_NUMBER

MAX_DIFF_LINES = 2000
MAX_TEXT = 80
FORMATTING = "Strikethrough, superscript and subscript"
BODY = "word/document.xml"
CAVEAT = "No supported prose or review changes detected (not a complete document comparison)."
CLOSING = "Only the prose and review metadata Pilcrow extracts are compared (not a complete document comparison)."
COVERAGE = "Coverage warnings (either side)"
FORMATS = ("text", "markdown", "html")
TRACKED = {"ins": "tracked insertion", "del": "tracked deletion",
           "moveFrom": "tracked move source", "moveTo": "tracked move destination"}

Entry = dict[str, Any]
# (old entry, new entry, old position, new position) -> a "~ ..." line, or None if not one change.
Change = Callable[[Entry, Entry, int, int], str | None]
Opcode = tuple[Literal["replace", "delete", "insert", "equal"], int, int, int, int]


def canonical(entry: Any) -> str:
    return json.dumps(entry, ensure_ascii=False, sort_keys=True)


def short(text: str | None) -> str:
    """Quote ``text`` on one line, cut to MAX_TEXT characters."""
    value = " ".join((text or "").split())
    if len(value) > MAX_TEXT:
        value = value[:MAX_TEXT - 1] + "…"
    return f'"{value}"'


def author(entry: Entry) -> str:
    return entry.get("author") or "(no author)"


def where(part: str | None) -> str:
    return "" if part in (None, BODY) else f" in {part}"


# Invisible characters

# Format characters that show nothing in the text, so a line that gained or lost one looks
# unchanged: their names as the review words them. A fixed table, not a unicodedata category
# lookup, so every Python gives the same result. The zero-width non-joiner (U+200C) and joiner
# (U+200D) are deliberately absent: they change how Persian, Indic and emoji text renders, so
# adding or removing one is an ordinary change.
INVISIBLE = {
    "\u00ad": "soft hyphen",
    "\u061c": "Arabic letter mark",
    "\u200b": "zero-width space",
    "\u200e": "left-to-right mark",
    "\u200f": "right-to-left mark",
    "\u202a": "left-to-right embedding",
    "\u202b": "right-to-left embedding",
    "\u202c": "pop directional formatting",
    "\u202d": "left-to-right override",
    "\u202e": "right-to-left override",
    "\u2060": "word joiner",
    "\u2066": "left-to-right isolate",
    "\u2067": "right-to-left isolate",
    "\u2068": "first strong isolate",
    "\u2069": "pop directional isolate",
    "\ufeff": "byte order mark",
}
INVISIBLE_CHAR = re.compile("[" + "".join(INVISIBLE) + "]")
# Runs of invisible characters between (and around) the other characters of a line.
VISIBLE_CHAR = re.compile("[^" + "".join(INVISIBLE) + "]")
WITHOUT_INVISIBLE = str.maketrans("", "", "".join(INVISIBLE))
NORMALIZATION = "Unicode normalization changed (the text is the same once composed)"


def code_point(char: str) -> str:
    return f"U+{ord(char):04X}"


def visible(text: str) -> str:
    """``text`` with each invisible character written as ⟨U+XXXX⟩."""
    return INVISIBLE_CHAR.sub(lambda m: f"⟨{code_point(m[0])}⟩", text)


def invisible_change(old: str, new: str) -> str | None:
    """What changed between two different lines that read the same, or None for any other pair.

    The lines read the same when they are equal once both are NFC-normalised and their
    invisible characters (INVISIBLE) are removed. The result names each invisible character
    added and removed, and says when the normalization changed.
    """
    a, b = unicodedata.normalize("NFC", old), unicodedata.normalize("NFC", new)
    if old == new or a.translate(WITHOUT_INVISIBLE) != b.translate(WITHOUT_INVISIBLE):
        return None
    # The other characters are equal, so compare the invisible runs between them one by one.
    added: Counter[str] = Counter()
    removed: Counter[str] = Counter()
    for run_a, run_b in zip(VISIBLE_CHAR.split(a), VISIBLE_CHAR.split(b), strict=True):
        if run_a == run_b:
            continue
        count_a, count_b = Counter(run_a), Counter(run_b)
        if count_a == count_b:  # the same characters in another order: all removed, all added
            removed += count_a
            added += count_b
        else:
            removed += count_a - count_b
            added += count_b - count_a
    parts = [f"{INVISIBLE[c]} ({code_point(c)}) added" for c in INVISIBLE if added[c]]
    parts += [f"{INVISIBLE[c]} ({code_point(c)}) removed" for c in INVISIBLE if removed[c]]
    if old.translate(WITHOUT_INVISIBLE) != new.translate(WITHOUT_INVISIBLE):
        parts.append(NORMALIZATION)
    return ", ".join(parts) or None


# Word marks (--word-diff)

# A replaced line pair is marked word by word only when its word tokens are at least this similar.
MIN_WORD_SIMILARITY = 0.5
# Lines with more word tokens than this are never paired: the whole lines are shown instead.
# Each Chinese or Japanese character counts as one token (see CJK).
MAX_WORD_TOKENS = 200
# Lines that already contain one of these could not be read back unambiguously, so are never marked.
MARKS = ("[-", "-]", "{+", "+}")
# Chinese and Japanese put no spaces between words, so each Han ideograph and kana is its own
# token: CJK Unified Ideographs Extension A, the iteration and closing marks 々 〆 and the
# ideographic zero 〇, Hiragana, Katakana, Katakana Phonetic Extensions, CJK Unified Ideographs,
# CJK Compatibility Ideographs, halfwidth katakana, and Extension B onward with its supplements.
# Hangul is not here: Korean puts spaces between words, so its words stay whole.
CJK = (
    "\u3005-\u3007\u3040-\u30ff\u31f0-\u31ff\u3400-\u4dbf\u4e00-\u9fff"
    "\uf900-\ufaff\uff66-\uff9f\U00020000-\U000323af"
)
# Characters that belong to the word before them but are not word characters to Python's \w:
# combining marks (vowel signs, viramas, diacritics, Arabic and Hebrew points, variation
# selectors) and the zero-width non-joiner and joiner, so हिंदी, كُتِبَ, می‌خواهم and a decomposed
# café are each one word. A fixed table, not unicodedata, so every Python gives the same tokens.
WORD_MARKS = COMBINING_MARKS + "\u200c\u200d"
# Single Chinese and Japanese characters, runs of other word characters, each with the marks
# after it, runs of whitespace, and single other characters (a mark with no word character
# before it among them): joined, they are the line. Text without a CJK character, combining
# mark or joiner gives the same tokens as r"\w+|\s+|[^\w\s]".
TOKEN = re.compile(rf"[{CJK}][{WORD_MARKS}]*|[^\W{CJK}](?:[^\W{CJK}]|[{WORD_MARKS}])*|\s+|[^\w\s]")


def tokens(line: str) -> list[str]:
    return TOKEN.findall(line)


def words(line_tokens: list[str]) -> list[str]:
    return [t for t in line_tokens if not t.isspace()]


def word_marks(old: str, new: str) -> str:
    """``old`` turned into ``new``, with removed tokens as [-…-] and added tokens as {+…+}.

    Changes separated only by unchanged whitespace merge into one mark, so a changed
    phrase reads as one edit. Inside a mark, each invisible character (see INVISIBLE)
    is written as ⟨U+XXXX⟩, so ``{+cof⟨U+200B⟩fee+}`` shows the zero-width space it adds;
    text outside the marks is left as it is. Dropping every {+…+} and the brackets of
    every [-…-] gives back ``old``, and dropping every [-…-] and the braces of every
    {+…+} gives ``new``, once each ⟨U+XXXX⟩ inside a mark is read as its character.
    Document text that itself holds ``⟨U+XXXX⟩`` inside a mark reads the same.
    """
    a, b = tokens(old), tokens(new)
    # Whitespace never starts a match (it would make long lines slow to align), but
    # unchanged whitespace next to a matched word is still part of the match.
    opcodes = difflib.SequenceMatcher(str.isspace, a, b, autojunk=False).get_opcodes()
    tags = [tag for tag, *_ in opcodes]
    spans = [[i1, i2, j1, j2] for _, i1, i2, j1, j2 in opcodes]
    # An inserted or deleted " word" can equally be read as "word "; always take the
    # second, so an added word reads "deliver {+all +}the" wherever the matcher put it.
    # Opcodes alternate between equal and changed, so a change's neighbours are equal.
    for n in range(1, len(opcodes) - 1):
        if tags[n] not in ("insert", "delete"):
            continue
        before, change, after = spans[n - 1:n + 2]
        side, lo, hi = (b, change[2], change[3]) if tags[n] == "insert" else (a, change[0], change[1])
        while after[1] - after[0] > 1 and side[lo].isspace() and side[lo] == side[hi]:
            before[1], before[3] = before[1] + 1, before[3] + 1
            change[:] = [k + 1 for k in change]
            after[0], after[2] = after[0] + 1, after[2] + 1
            lo, hi = lo + 1, hi + 1
    # An equal opcode that is neither first nor last sits between two changes; when it
    # is only whitespace, it joins them into one mark.
    runs: list[tuple[bool, list[int]]] = []
    for n, (tag, span) in enumerate(zip(tags, spans, strict=True)):
        changed = tag != "equal" or (0 < n < len(tags) - 1 and all(t.isspace() for t in a[span[0]:span[1]]))
        if changed and runs and runs[-1][0]:
            runs[-1][1][1], runs[-1][1][3] = span[1], span[3]
        else:
            runs.append((changed, list(span)))
    result = []
    for changed, (i1, i2, j1, j2) in runs:
        removed, added = "".join(a[i1:i2]), "".join(b[j1:j2])
        if not changed:
            result.append(removed)
            continue
        result.append((f"[-{visible(removed)}-]" if removed else "") + (f"{{+{visible(added)}+}}" if added else ""))
    return "".join(result)


def pairable(old: str, new: str) -> bool:
    """True when ``old`` and ``new`` can be shown as one marked line (see MIN_WORD_SIMILARITY)."""
    if any(mark in line for line in (old, new) for mark in MARKS):
        return False
    # A table row line's cell delimiters say nothing about its text, so two unrelated rows
    # never pair on their pipes alone.
    a, b = ([t for t in words(tokens(line)) if t != "|"] for line in (old, new))
    if len(a) > MAX_WORD_TOKENS or len(b) > MAX_WORD_TOKENS:
        return False
    return difflib.SequenceMatcher(None, a, b, autojunk=False).ratio() >= MIN_WORD_SIMILARITY


def paired(olds: list[str], news: list[str], shown: int | None = None) -> list[str] | None:
    """One line per pair of a replaced block, or None when the block must be shown as whole lines.

    Lines pair 1:1 by position only when the block replaces as many lines as it adds and
    every pair is pairable; an unchanged pair (a line the alignment did not match) is context.
    Only the first ``shown`` lines (all by default) are worded; the rest, past the
    MAX_DIFF_LINES cap, are only counted, so they are left empty.
    """
    if len(olds) != len(news) or not all(pairable(a, b) for a, b in zip(olds, news, strict=True)):
        return None
    return ["" if shown is not None and n >= shown else f" {a}" if a == b else f"~ {word_marks(a, b)}"
            for n, (a, b) in enumerate(zip(olds, news, strict=True))]


# A prose line that starts with a typed paragraph number, after any indentation and list or
# heading marker: "12. The Customer pays.", "  - 2.3. Scope", "1. 4. Notice", "# IV. Results".
NUMBERED_LINE = re.compile(r"(\s*(?:-\s|1\.\s|#+\s)?)" + PARAGRAPH_NUMBER.pattern)
# A flat table row cell's leading merge prefixes and optional heading marker, then a typed number.
ROW_NUMBERED = re.compile(
    r"((?:\[span=(?:[^\\\]]|\\.)*\] )?(?:\[vertical-merge=(?:[^\\\]]|\\.)*\] )?(?:#+\s)?)"
    + PARAGRAPH_NUMBER.pattern
)


def row_number_key(line: str) -> str:
    """``line`` (a flat table row) with each cell's leading typed paragraph number replaced by NUL."""
    cells: list[str] = []
    start = index = 2
    end = len(line) - 2
    while index < end:
        if line[index] == "\\":
            if index + 1 >= end:
                return line
            index += 2
        elif index + 3 <= end and line.startswith(" | ", index):
            cells.append(line[start:index])
            start = index = index + 3
        elif line[index] == "|":
            return line
        else:
            index += 1
    cells.append(line[start:end])
    keyed = [cell if (m := ROW_NUMBERED.match(cell)) is None else f"{m[1]}\0{cell[m.end():]}" for cell in cells]
    return "| " + " | ".join(keyed) + " |"


def number_key(line: str) -> str:
    """``line`` with its typed paragraph number replaced by NUL, which prose never contains."""
    if len(line) >= 4 and line.startswith("| ") and line.endswith(" |"):
        return row_number_key(line)
    match = NUMBERED_LINE.match(line)
    return line if match is None else f"{match[1]}\0{line[match.end():]}"


# A gap with no line unique to both sides is aligned by difflib when it has at most this many
# line pairs: difflib's time grows faster than the pairs, so larger gaps use shortest_edit.
MAX_DIFFLIB_PAIRS = 40_000
# shortest_edit gives up past MAX_EDITS edits or MAX_EDIT_STEPS actual diagonal and match steps;
# the gap is then aligned with difflib's popular-line heuristic (autojunk), which can miss matches,
# when it has at most MAX_JUNK_PAIRS line pairs, and is otherwise shown as replaced, so time stays bounded.
MAX_EDIT_STEPS = 2_000_000
MAX_EDITS = 1000
MAX_JUNK_PAIRS = 1_000_000


def shortest_edit(a: Sequence[str], b: Sequence[str], limit: int,
                  max_steps: int | None = None) -> list[tuple[int, int, int]] | None:
    """The (i, j, size) matching blocks of a shortest edit script turning ``a`` into ``b``
    (Myers' O((N+M)D) algorithm), or None when that script needs more than ``limit`` edits
    or ``max_steps`` diagonal and match steps.
    """
    n, m = len(a), len(b)
    limit = min(limit, n + m)
    offset = limit + 1
    # x[k + offset] is the furthest a-position reached on diagonal k = x - y; rounds[d] keeps
    # the reach of diagonals -d..d after d edits, to walk the path back.
    x_on = [0] * (2 * limit + 3)
    rounds: list[list[int]] = []
    steps = 0
    for d in range(limit + 1):
        for k in range(-d, d + 1, 2):
            idx = offset + k
            down = x_on[idx + 1]
            x = down if k == -d or (k != d and x_on[idx - 1] < down) else x_on[idx - 1] + 1
            start = x
            y = x - k
            while x < n and y < m and a[x] == b[y]:
                x += 1
                y += 1
            steps += 1 + (x - start)
            if max_steps is not None and steps > max_steps:
                return None
            x_on[idx] = x
            if x >= n and y >= m:
                rounds.append(x_on[offset - d:offset + d + 1])
                return walked_back(rounds, n, m)
        rounds.append(x_on[offset - d:offset + d + 1])
    return None


def walked_back(rounds: list[list[int]], n: int, m: int) -> list[tuple[int, int, int]]:
    """The matching blocks of the edit path whose diagonal reaches are ``rounds`` (see shortest_edit)."""
    blocks: list[tuple[int, int, int]] = []
    x, y = n, m
    for d in range(len(rounds) - 1, 0, -1):
        previous = rounds[d - 1]  # diagonal k is previous[k + d - 1]
        k = x - y
        down = k == -d or (k != d and previous[k - 1 + d - 1] < previous[k + 1 + d - 1])
        k_before = k + 1 if down else k - 1
        x_before = previous[k_before + d - 1]
        y_before = x_before - k_before
        # One insertion (down) or deletion (right), then a run of equal lines up to (x, y).
        start = x_before if down else x_before + 1
        if x > start:
            blocks.append((start, y - (x - start), x - start))
        x, y = x_before, y_before
    if x:
        blocks.append((0, 0, x))
    return blocks[::-1]


def unique_anchors(a: Sequence[str], alo: int, ahi: int,
                   b: Sequence[str], blo: int, bhi: int) -> list[tuple[int, int]]:
    """The longest in-order run of (i, j) pairs of lines that occur exactly once in each range."""
    count_a: Counter[str] = Counter(a[alo:ahi])
    count_b: Counter[str] = Counter(b[blo:bhi])
    position_b = {b[j]: j for j in range(blo, bhi) if count_b[b[j]] == 1 and count_a[b[j]] == 1}
    pairs = [(i, position_b[a[i]]) for i in range(alo, ahi) if a[i] in position_b]
    # Longest increasing subsequence of the j's, by patience sorting: tops[k] is the pair
    # index that ends the best run of length k + 1, and back links each pair to its predecessor.
    tops: list[int] = []
    top_js: list[int] = []
    back: list[int] = []
    for n, (_, j) in enumerate(pairs):
        k = bisect.bisect_left(top_js, j)
        back.append(tops[k - 1] if k else -1)
        if k == len(tops):
            tops.append(n)
            top_js.append(j)
        else:
            tops[k], top_js[k] = n, j
    run: list[tuple[int, int]] = []
    n = tops[-1] if tops else -1
    while n >= 0:
        run.append(pairs[n])
        n = back[n]
    return run[::-1]


def gap_alignment(a: Sequence[str], b: Sequence[str]) -> Sequence[tuple[int, int, int]]:
    """The (i, j, size) matching blocks of two runs of lines with no line unique to both."""
    pairs = len(a) * len(b)
    if pairs <= MAX_DIFFLIB_PAIRS:
        return difflib.SequenceMatcher(None, a, b, autojunk=False).get_matching_blocks()
    edits = shortest_edit(a, b, MAX_EDITS, MAX_EDIT_STEPS)
    if edits is not None:
        return edits
    if pairs <= MAX_JUNK_PAIRS:
        return difflib.SequenceMatcher(None, a, b, autojunk=True).get_matching_blocks()
    return []


class ProseLines(difflib.SequenceMatcher[str]):
    """Aligns prose lines on the lines that occur once on each side (patience diff), so the
    many blank and repeated lines of a long document never pair up the wrong copies.

    The common head and tail are matched first; the rest is split at the longest in-order run
    of lines unique to both sides, and each gap between them is aligned the same way. A small
    gap without such a line is aligned by ``difflib.SequenceMatcher`` without its popular-line
    heuristic, and a larger one as ``gap_alignment`` says, so the time stays bounded.
    ``get_opcodes`` and ``get_grouped_opcodes`` work as in difflib, on this alignment.
    """

    def __init__(self, a: list[str], b: list[str]) -> None:
        super().__init__(None, a, b, autojunk=False)
        self.lines = a, b
        self.blocks: list[difflib.Match] | None = None

    def get_matching_blocks(self) -> list[difflib.Match]:
        if self.blocks is not None:
            return self.blocks
        a, b = self.lines
        found: list[tuple[int, int, int]] = []
        gaps = [(0, len(a), 0, len(b))]
        while gaps:
            alo, ahi, blo, bhi = gaps.pop()
            head = 0
            while alo + head < ahi and blo + head < bhi and a[alo + head] == b[blo + head]:
                head += 1
            if head:
                found.append((alo, blo, head))
                alo, blo = alo + head, blo + head
            tail = 0
            while alo < ahi - tail and blo < bhi - tail and a[ahi - 1 - tail] == b[bhi - 1 - tail]:
                tail += 1
            if tail:
                ahi, bhi = ahi - tail, bhi - tail
                found.append((ahi, bhi, tail))
            if alo == ahi or blo == bhi:
                continue
            anchors = unique_anchors(a, alo, ahi, b, blo, bhi)
            if anchors:
                for i, j in anchors:
                    gaps.append((alo, i, blo, j))
                    found.append((i, j, 1))
                    alo, blo = i + 1, j + 1
                gaps.append((alo, ahi, blo, bhi))
                continue
            found += [(alo + i, blo + j, size) for i, j, size in gap_alignment(a[alo:ahi], b[blo:bhi]) if size]
        # Join touching blocks, as difflib does, and end with its (len(a), len(b), 0) sentinel.
        joined: list[list[int]] = []
        for i, j, size in sorted(found):
            if joined and joined[-1][0] + joined[-1][2] == i and joined[-1][1] + joined[-1][2] == j:
                joined[-1][2] += size
            else:
                joined.append([i, j, size])
        self.blocks = [difflib.Match(i, j, size) for i, j, size in slid_up(joined, a, b)]
        return self.blocks


def slid_up(blocks: list[list[int]], a: Sequence[str], b: Sequence[str]) -> list[list[int]]:
    """``blocks`` with each inserted or deleted run moved up as far as equal lines allow, plus the
    (len(a), len(b), 0) sentinel.

    An added paragraph and its blank line can be shown either way round; difflib shows the blank
    line first, and so does this, so a block of lines added before a like block stays whole.
    The first block may be used up; any other keeps a line, so two changes never merge.
    """
    result: list[list[int]] = []
    for i, j, size in [*blocks, [len(a), len(b), 0]]:
        if result:
            previous = result[-1]
            end_a, end_b = previous[0] + previous[2], previous[1] + previous[2]
            side, before, last = (a, end_a - 1, i - 1) if i > end_a else (b, end_b - 1, j - 1)
            if (i > end_a) != (j > end_b):
                keep = 0 if previous[:2] == [0, 0] else 1
                while previous[2] > keep and side[before] == side[last]:
                    previous[2], before, last = previous[2] - 1, before - 1, last - 1
                    i, j, size = i - 1, j - 1, size + 1
                if not previous[2]:
                    result.pop()
        result.append([i, j, size])
    if result[-1][2]:
        result.append([len(a), len(b), 0])
    return result


class NumberedLines(ProseLines):
    """Aligns prose lines as if their typed paragraph numbers were equal, so inserting a clause
    pairs each renumbered clause with itself instead of with the clause that took its number.

    A line whose text matched but whose number changed is a one-line replacement. Lines without
    a typed number are aligned exactly as ``ProseLines`` aligns them.
    """

    def __init__(self, old: list[str], new: list[str]) -> None:
        super().__init__([number_key(line) for line in old], [number_key(line) for line in new])
        self.old, self.new = old, new

    def get_opcodes(self) -> list[Opcode]:
        codes: list[Opcode] = []
        for tag, i1, i2, j1, j2 in super().get_opcodes():
            if tag != "equal":
                codes.append((tag, i1, i2, j1, j2))
                continue
            # Split the matched run into runs of identical lines and of renumbered ones. A
            # renumbered run never merges with a replaced block before it, so it stays 1:1.
            first = len(codes)
            for offset in range(i2 - i1):
                same = self.old[i1 + offset] == self.new[j1 + offset]
                kind: Literal["equal", "replace"] = "equal" if same else "replace"
                if len(codes) > first and codes[-1][0] == kind:
                    previous = codes[-1]
                    codes[-1] = (kind, previous[1], i1 + offset + 1, previous[3], j1 + offset + 1)
                else:
                    codes.append((kind, i1 + offset, i1 + offset + 1, j1 + offset, j1 + offset + 1))
        return codes


def span(start: int, stop: int) -> str:
    """A unified diff hunk range, as difflib writes it."""
    length = stop - start
    if length == 1:
        return f"{start + 1}"
    return f"{start if length == 0 else start + 1},{length}"


def alignment(old: list[str], new: list[str], marks: bool = False) -> ProseLines:
    """The prose diff's alignment of two runs of lines: ``NumberedLines`` with ``marks``, else ``ProseLines``."""
    return NumberedLines(old, new) if marks else ProseLines(old, new)


def unified_diff(old: list[str], new: list[str], matcher: ProseLines | None = None) -> list[str]:
    """``difflib.unified_diff(old, new, "OLD", "NEW", n=3, lineterm="")``, aligned by ``ProseLines``
    (or by ``matcher``, an alignment of the same lines)."""
    lines: list[str] = []
    for group in (matcher or ProseLines(old, new)).get_grouped_opcodes(3):
        if not lines:
            lines = ["--- OLD", "+++ NEW"]
        first, last = group[0], group[-1]
        lines.append(f"@@ -{span(first[1], last[2])} +{span(first[3], last[4])} @@")
        for tag, i1, i2, j1, j2 in group:
            if tag == "equal":
                lines += [f" {line}" for line in old[i1:i2]]
                continue
            lines += [f"-{line}" for line in old[i1:i2]]
            lines += [f"+{line}" for line in new[j1:j2]]
    return lines


def word_diff(old: list[str], new: list[str], matcher: ProseLines | None = None) -> list[str]:
    """The unified diff of ``unified_diff``, with each pairable replaced block as marked lines.

    Lines are aligned by ``NumberedLines`` (or by ``matcher``, an alignment of the same lines),
    so a renumbered clause is one marked line.
    """
    lines = ["--- OLD", "+++ NEW"]
    for group in (matcher or NumberedLines(old, new)).get_grouped_opcodes(3):
        first, last = group[0], group[-1]
        lines.append(f"@@ -{span(first[1], last[2])} +{span(first[3], last[4])} @@")
        for tag, i1, i2, j1, j2 in group:
            if tag == "equal":
                lines += [f" {line}" for line in old[i1:i2]]
                continue
            marked = paired(old[i1:i2], new[j1:j2], MAX_DIFF_LINES - len(lines)) if tag == "replace" else None
            if marked is not None:
                lines += marked
                continue
            lines += [f"-{line}" for line in old[i1:i2]]
            lines += [f"+{line}" for line in new[j1:j2]]
    return lines


def prose_diff(old: str, new: str, marks: bool = False, matcher: ProseLines | None = None) -> list[str]:
    """The unified prose diff, cut at MAX_DIFF_LINES with a note; empty when the prose is unchanged.

    With ``marks``, replaced lines that pair up are shown once, with word marks (see ``paired``).
    ``matcher``, if given, is ``alignment(old.splitlines(), new.splitlines(), marks)``, already made.
    """
    if old == new:
        return []
    if marks:
        diff = word_diff(old.splitlines(), new.splitlines(), matcher)
    else:
        diff = unified_diff(old.splitlines(), new.splitlines(), matcher)
    lines = diff[:MAX_DIFF_LINES]
    if len(diff) > MAX_DIFF_LINES:
        lines.append(f"… {len(diff) - MAX_DIFF_LINES} more diff lines omitted")
    return lines


def may_hide(prose: str) -> bool:
    """True when ``prose`` holds an invisible character or is not NFC-normalised."""
    return INVISIBLE_CHAR.search(prose) is not None or not unicodedata.is_normalized("NFC", prose)


def same_reading(line: str) -> str:
    """``line`` as it reads: NFC-normalised, without its invisible characters (INVISIBLE)."""
    return unicodedata.normalize("NFC", line).translate(WITHOUT_INVISIBLE)


def invisible_pairs(olds: Sequence[str], news: Sequence[str]) -> Iterator[tuple[int, int, str]]:
    """(old index, new index, what changed) for each pair of a replaced block whose lines
    differ only invisibly (see ``invisible_change``).

    With as many new lines as old ones, lines pair by position. Otherwise an old line pairs
    with a new line only when the two read the same and that reading is non-blank and occurs
    exactly once among ``olds`` and exactly once among ``news``: no other pairing is guessed.
    """
    if len(olds) == len(news):
        for k, (old, new) in enumerate(zip(olds, news, strict=True)):
            change = invisible_change(old, new)
            if change is not None:
                yield k, k, change
        return
    readings_a, readings_b = [same_reading(line) for line in olds], [same_reading(line) for line in news]
    count_a, count_b = Counter(readings_a), Counter(readings_b)
    position_a = {reading: i for i, reading in enumerate(readings_a) if count_a[reading] == 1}
    for j, reading in enumerate(readings_b):
        if count_b[reading] == 1 and reading.strip() and reading in position_a:
            i = position_a[reading]
            change = invisible_change(olds[i], news[j])
            if change is not None:
                yield i, j, change


def invisible_lines(old: str, new: str, marks: bool = False, matcher: ProseLines | None = None,
                    found: Sequence[tuple[int, int, int, int]] | None = None) -> list[str]:
    """One "~ line N: …" per changed prose line that differs from its old line only invisibly.

    Lines pair inside each replaced block of the alignment ``marks`` selects (``matcher``, if
    already made), and inside each block ``moves`` finds (``found``, if already found), on the
    alignment ``moved_lines`` shows it with; see ``invisible_pairs``. N is the new line's number,
    entries are in new-line order, one per line. Cut at MAX_DIFF_LINES with a note.
    """
    if old == new or not (may_hide(old) or may_hide(new)):
        return []
    a, b = old.splitlines(), new.splitlines()
    matcher = matcher or alignment(a, b, marks)
    changes: dict[int, str] = {}  # new line -> what changed
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "replace":
            for _, j, change in invisible_pairs(a[i1:i2], b[j1:j2]):
                changes.setdefault(j1 + j, change)
    if found is None:
        found = moves(a, b, matcher.get_opcodes())
    for i1, i2, j1, j2 in found:
        olds, news = a[i1:i2], b[j1:j2]
        for tag, o1, o2, n1, n2 in alignment(olds, news, marks).get_opcodes():
            if tag == "replace":
                for _, j, change in invisible_pairs(olds[o1:o2], news[n1:n2]):
                    changes.setdefault(j1 + n1 + j, change)
    lines = [f"~ line {j + 1}: {changes[j]}" for j in sorted(changes)]
    shown = lines[:MAX_DIFF_LINES]
    if len(lines) > MAX_DIFF_LINES:
        shown.append(f"… {len(lines) - MAX_DIFF_LINES} more invisible changes omitted")
    return shown


# Moved prose

# A line that only opens or closes a block (a table, row, cell, text box, note, chart, diagram,
# header or footer), a bare field, or the placeholder of an empty block: it says nothing about
# which text moved, so it is never an anchor.
STRUCTURAL_LINE = re.compile(r"\[/?[A-Za-z][A-Za-z -]*\]|\[Cell [^\]]*\]|\(empty\)")
MOVED = "Moved prose"


def moves(a: Sequence[str], b: Sequence[str], opcodes: Iterable[Opcode]) -> list[tuple[int, int, int, int]]:
    """The old lines i1:i2 and new lines j1:j2 of each block of prose the alignment shows as
    removed in one place and added in another, in old order.

    An anchor is a removed line equal to an added line of another changed block, non-blank,
    not a STRUCTURAL_LINE, and occurring exactly once in ``a`` and once in ``b``. Anchors that
    follow each other on both sides, with only removed (or added) lines between them, form a
    block; a block counts only with at least 2 anchors that make up at least half of its
    non-blank lines on each side. Anything less is left as removed and added lines.

    A counted block then takes in the removed and added lines just before and after it, a pair
    at a time, while each pair is equal or pairs up as one edited line (see ``pairable``), so a
    renamed heading or an edited last sentence belongs to the block it moved with. Blank and
    STRUCTURAL_LINE pairs are taken only on the way to such a line.
    """
    removed: dict[int, int] = {}  # old line -> its opcode
    added: dict[int, int] = {}  # new line -> its opcode
    for n, (tag, i1, i2, j1, j2) in enumerate(opcodes):
        if tag != "equal":
            removed.update(dict.fromkeys(range(i1, i2), n))
            added.update(dict.fromkeys(range(j1, j2), n))
    count_a, count_b = Counter(a), Counter(b)
    position_b = {b[j]: j for j in added
                  if count_b[b[j]] == 1 and count_a[b[j]] == 1 and b[j].strip() and not STRUCTURAL_LINE.fullmatch(b[j])}
    anchors = [(i, position_b[a[i]]) for i in removed
               if a[i] in position_b and removed[i] != added[position_b[a[i]]]]
    anchors.sort()
    rank = {j: r for r, j in enumerate(sorted(j for _, j in anchors))}
    blocks: list[list[tuple[int, int]]] = []
    for i, j in anchors:
        if blocks:
            pi, pj = blocks[-1][-1]
            if (rank[j] == rank[pj] + 1 and all(k in removed for k in range(pi + 1, i))
                    and all(k in added for k in range(pj + 1, j))):
                blocks[-1].append((i, j))
                continue
        blocks.append([(i, j)])
    spans = []
    for block in blocks:
        (i1, j1), (i2, j2) = block[0], block[-1]
        old_lines, new_lines = a[i1:i2 + 1], b[j1:j2 + 1]
        if len(block) >= 2 and all(2 * len(block) >= sum(1 for line in lines if line.strip())
                                   for lines in (old_lines, new_lines)):
            spans.append([i1, i2 + 1, j1, j2 + 1])
    taken_a = {i for i1, i2, _, _ in spans for i in range(i1, i2)}
    taken_b = {j for _, _, j1, j2 in spans for j in range(j1, j2)}

    def joins(i: int, j: int) -> bool:
        """Whether old line i and new line j, both changed and in no block, can join one."""
        return (i in removed and j in added and i not in taken_a and j not in taken_b
                and (a[i] == b[j] or pairable(a[i], b[j])))

    for span in spans:
        for step in (-1, 1):
            i, j = (span[0] - 1, span[2] - 1) if step < 0 else (span[1], span[3])
            reach = 0
            for k in itertools.count():
                if not joins(i + step * k, j + step * k):
                    break
                if any(line.strip() and not STRUCTURAL_LINE.fullmatch(line) for line in (a[i + step * k], b[j + step * k])):
                    reach = k + 1
            taken_a.update(i + step * k for k in range(reach))
            taken_b.update(j + step * k for k in range(reach))
            if step < 0:
                span[0], span[2] = span[0] - reach, span[2] - reach
            else:
                span[1], span[3] = span[1] + reach, span[3] + reach
    return [(i1, i2, j1, j2) for i1, i2, j1, j2 in spans]


def moved_lines(a: list[str], b: list[str], matcher: ProseLines, marks: bool = False,
                found: Sequence[tuple[int, int, int, int]] | None = None) -> tuple[list[str], int]:
    """The "Moved prose" lines of an alignment of ``a`` and ``b``, and the number of moved blocks.

    One "~ old lines … → new lines …" line per block of ``moves`` (``found``, if already
    found), followed, when the block changed on the way, by its removed and added lines
    indented two spaces; with ``marks``, replaced lines that pair up are one marked line, as
    in the prose diff. Line numbers count from 1, as the diff's do. Cut at MAX_DIFF_LINES
    with a note.
    """
    if found is None:
        found = moves(a, b, matcher.get_opcodes())
    lines: list[str] = []
    for i1, i2, j1, j2 in found:
        where_ = f"~ old lines {i1 + 1}–{i2} → new lines {j1 + 1}–{j2}"
        olds, news = a[i1:i2], b[j1:j2]
        if olds == news:
            lines.append(f"{where_}, unchanged: {short(olds[0])} … {short(olds[-1])}")
            continue
        changes: list[str] = []
        count = 0
        for tag, o1, o2, n1, n2 in alignment(olds, news, marks).get_opcodes():
            if tag == "equal":
                continue
            count += max(o2 - o1, n2 - n1)
            shown = max(0, MAX_DIFF_LINES - len(lines) - len(changes) - 1)
            marked = paired(olds[o1:o2], news[n1:n2], shown) if marks and tag == "replace" else None
            if marked is not None:
                changes += [f"  {line}" for line in marked]
                continue
            changes += ["  -" + (f" {line}" if line else "") for line in olds[o1:o2]]
            changes += ["  +" + (f" {line}" if line else "") for line in news[n1:n2]]
        lines += [f"{where_}, {count} line{'' if count == 1 else 's'} changed:", *changes]
    if len(lines) > MAX_DIFF_LINES:
        lines = [*lines[:MAX_DIFF_LINES], f"… {len(lines) - MAX_DIFF_LINES} more moved prose lines omitted"]
    return lines, len(found)


def aligned(old: Sequence[Entry], new: Sequence[Entry],
            key: Callable[[Entry], str] = canonical) -> list[tuple[list[int], list[int]]]:
    """The unmatched (old positions, new positions) of each differing block of an alignment."""
    a, b = [key(e) for e in old], [key(e) for e in new]
    # Trim the common ends first: aligning many repeated entries is quadratic, and most
    # reviews change a few entries of a long, otherwise identical sequence.
    head = 0
    while head < min(len(a), len(b)) and a[head] == b[head]:
        head += 1
    tail = 0
    while tail < min(len(a), len(b)) - head and a[-1 - tail] == b[-1 - tail]:
        tail += 1
    if head + tail == len(a) == len(b):
        return []
    matcher = difflib.SequenceMatcher(None, a[head:len(a) - tail], b[head:len(b) - tail], autojunk=False)
    return [(list(range(head + i1, head + i2)), list(range(head + j1, head + j2)))
            for tag, i1, i2, j1, j2 in matcher.get_opcodes() if tag != "equal"]


def entries_section(old: Sequence[Entry], new: Sequence[Entry], describe: Callable[[Entry, int], str],
                    change: Change | None = None, key: Callable[[Entry], str] = canonical) -> list[str]:
    """Removed/added lines, with ``change`` wording pairs in the same position of a replaced block."""
    lines = []
    for olds, news in aligned(old, new, key):
        changes: list[str] = []
        unpaired_old, unpaired_new = list(olds), list(news)
        if change is not None:
            for i, j in zip(olds, news, strict=False):  # positional only within one block the alignment replaced
                line = change(old[i], new[j], i, j)
                if line is not None:
                    changes.append(line)
                    unpaired_old.remove(i)
                    unpaired_new.remove(j)
        lines += [f"- removed {describe(old[i], i)}" for i in unpaired_old]
        lines += changes
        lines += [f"+ added {describe(new[j], j)}" for j in unpaired_new]
    return lines


def only_differs(old: Entry, new: Entry, *fields: str) -> bool:
    """True when ``old`` and ``new`` differ, and only in ``fields``."""
    rest = [k for k in {*old, *new} if k not in fields]
    return old != new and all(old.get(k) == new.get(k) for k in rest)


# Comments


def comment_view(comments: Sequence[Entry]) -> list[Entry]:
    """Comments with ``reply_to`` replaced by the parent's identity.

    A reply's raw ``reply_to`` is a position, so inserting an earlier comment would
    change every later reply; the parent's author, text and anchor do not. When that
    identity is shared by several comments, the position is kept too, so moving a
    reply between look-alike parents is still a difference.
    """
    def identity(entry: Entry) -> list[Any]:
        return [author(entry), entry.get("text"), entry.get("anchor"), entry.get("anchor_part")]
    shared = Counter(canonical(identity(entry)) for entry in comments)
    result = []
    for entry in comments:
        view = {k: v for k, v in entry.items() if k != "reply_to"}
        parent = entry.get("reply_to")
        if isinstance(parent, int) and 0 <= parent < len(comments):
            view["parent"] = identity(comments[parent])
            if shared[canonical(view["parent"])] > 1:
                view["parent"].append(parent)
        else:
            view["parent"] = parent  # None, or a position that names no comment
        result.append(view)
    return result


def anchor(entry: Entry) -> str:
    value = entry.get("anchor")
    if value is None:
        return "with no anchor"
    if value == "":
        return "at a point" + where(entry.get("anchor_part"))
    return "on " + short(value) + where(entry.get("anchor_part"))


def describe_comment(entry: Entry) -> str:
    resolved = entry.get("resolved")
    state = " (resolved)" if resolved is True else " (open)" if resolved is False else ""
    parent = entry.get("parent")
    if isinstance(parent, list):
        parent_author, parent_text, parent_anchor, parent_part = parent[:4]
        which = f" (comment {parent[4] + 1})" if len(parent) > 4 else ""  # look-alike parents
        on = anchor({"anchor": parent_anchor, "anchor_part": parent_part})
        return (f"reply by {author(entry)} to {parent_author}'s comment {short(parent_text)} {on}{which}:"
                f" {short(entry.get('text'))}{state}")
    if parent is not None:
        return f"reply by {author(entry)} to a missing comment {parent + 1}: {short(entry.get('text'))}{state}"
    return f"comment by {author(entry)} {anchor(entry)}: {short(entry.get('text'))}{state}"


# Field groups that one comment edit changes, and how to word the edit.
COMMENT_EDITS: list[tuple[tuple[str, ...], Callable[[Entry, Entry], str | None]]] = [
    # Resolved state is worded only when both sides know it; null means the document does not say.
    (("resolved",), lambda old, new: None if None in (old.get("resolved"), new.get("resolved")) else
        f"~ {'resolved' if new['resolved'] else 'reopened'} {describe_comment({**new, 'resolved': None})}"),
    (("anchor", "anchor_part"), lambda old, new:
        f"~ re-anchored {describe_comment({**new, 'resolved': None, 'anchor': old.get('anchor'), 'anchor_part': old.get('anchor_part')})}"
        f" → now {anchor(new)}"),
    (("text",), lambda old, new:
        f"~ edited text of {describe_comment({**old, 'parent': new.get('parent'), 'resolved': None})} → {short(new.get('text'))}"),
]


def valid_parent(raw: Sequence[Entry], index: int) -> int | None:
    """The parent comment position of ``raw[index]`` when it names an existing comment, else None."""
    parent = raw[index].get("reply_to")
    return parent if isinstance(parent, int) and 0 <= parent < len(raw) else None


def through_pairs(view: Sequence[Entry], raw: Sequence[Entry], pairs: dict[int, int], side: str) -> list[Entry]:
    """``view`` with each reply's parent replaced by its parent's pairing, or an unpaired marker.

    ``pairs`` maps a paired parent's position to the position of the new comment it is
    paired with, so two replies whose parents are paired with each other compare equal
    however the parent itself changed, while a reply whose parent is not paired cannot
    match through its parent's raw identity.
    """
    result = []
    for index, entry in enumerate(view):
        parent = valid_parent(raw, index)
        if parent is None:
            result.append(entry)
        elif parent in pairs:
            result.append({**entry, "parent": {"paired": pairs[parent]}})
        else:
            result.append({**entry, "parent": {"unpaired": side, "index": parent}})
    return result


def comments_section(old_raw: Sequence[Entry], new_raw: Sequence[Entry]) -> list[str]:
    old, new = comment_view(old_raw), comment_view(new_raw)
    blocks = aligned(old, new)
    unmatched_old = {i for olds, _ in blocks for i in olds}
    unmatched_new = {j for _, news in blocks for j in news}
    # Entries outside the differing blocks are equal and pair up in order.
    pairs = dict(zip((i for i in range(len(old)) if i not in unmatched_old),
                     (j for j in range(len(new)) if j not in unmatched_new), strict=True))
    # A matched reply only counts as unchanged when its parent is paired with its new parent;
    # hold back any others until a later round pairs their parents, or leave them unmatched.
    pruned: set[tuple[int, int]] = set()
    while True:
        drop = [(i, j) for i, j in pairs.items()
                if (op := valid_parent(old_raw, i)) is not None
                and pairs.get(op) != valid_parent(new_raw, j)]
        if not drop:
            break
        for i, j in drop:
            del pairs[i]
            pruned.add((i, j))
    if pruned:
        anchors = [*sorted(pairs.items()), (len(old), len(new))]
        blocks, prev_i, prev_j = [], 0, 0
        for i, j in anchors:
            if i > prev_i or j > prev_j:
                blocks.append((list(range(prev_i, i)), list(range(prev_j, j))))
            prev_i, prev_j = i + 1, j + 1
        unmatched_old = {i for olds, _ in blocks for i in olds}
        unmatched_new = {j for _, news in blocks for j in news}
    edits: dict[int, tuple[int, str | None]] = {}  # old position -> (new position, line or None for no change)
    # Pair parents before their replies: each round compares replies through the pairs of the
    # rounds before it, and the rounds stop once one pairs nothing, even on a reply_to cycle.
    found = True
    while found:
        found = False
        new_paired = set(pairs.values())
        old_now = through_pairs(old, old_raw, pairs, "old")
        new_now = through_pairs(new, new_raw, {j: j for j in new_paired}, "new")
        # Exact matches through a paired parent: pair in order even for identical replies.
        by_key: dict[str, list[int]] = {}
        for j in sorted(unmatched_new - new_paired):
            by_key.setdefault(canonical(new_now[j]), []).append(j)
        for i in sorted(unmatched_old - pairs.keys()):
            candidates = by_key.get(canonical(old_now[i]))
            if not candidates:
                continue
            # Match a reply whose parent changed, or one aligned in place before its parent paired;
            # an entry equal on its own that moved stays removed and added.
            match = next((c for c in candidates if old[i] != new[c] or (i, c) in pruned), None)
            if match is None:
                continue
            candidates.remove(match)
            pairs[i] = match
            edits[i] = (match, None)
            new_paired.add(match)
            found = True
        for fields, word in COMMENT_EDITS:
            def key(entry: Entry, fields: tuple[str, ...] = fields) -> str:
                return canonical({k: v for k, v in entry.items() if k not in fields})
            old_keys, new_keys = Counter(map(key, old_now)), Counter(map(key, new_now))
            new_position = {key(entry): j for j, entry in enumerate(new_now)}
            for i in sorted(unmatched_old - pairs.keys()):
                k = key(old_now[i])
                # The metadata must identify this comment on both sides: exactly one each.
                if old_keys[k] != 1 or new_keys[k] != 1:
                    continue
                j = new_position[k]
                if j not in unmatched_new or j in new_paired or not only_differs(old_now[i], new_now[j], *fields):
                    continue
                line = word(old[i], new[j])
                if line is None:
                    continue
                pairs[i] = j
                edits[i] = (j, line)
                new_paired.add(j)
                found = True
    paired_new = {j for j, _ in edits.values()}
    lines = []
    for olds, news in blocks:
        for i in olds:
            line = edits[i][1] if i in edits else f"- removed {describe_comment(old[i])}"
            if line is not None:
                lines.append(line)
        lines += [f"+ added {describe_comment(new[j])}" for j in news if j not in paired_new]
    return lines


# Other categories


def describe_tracked(entry: Entry, _: int) -> str:
    kind = TRACKED.get(entry.get("kind", ""), f"tracked {entry.get('kind')}")
    return f"{kind} by {author(entry)}{where(entry.get('part'))}: {short(entry.get('text'))}"


def describe_link(entry: Entry, _: int) -> str:
    return f"link {short(entry.get('text'))} → {entry.get('target')}{where(entry.get('part'))}"


def change_link(old: Entry, new: Entry, _: int, __: int) -> str | None:
    if only_differs(old, new, "target"):
        return f"~ link {short(new.get('text'))}{where(new.get('part'))}: {old.get('target')} → {new.get('target')}"
    if only_differs(old, new, "text"):
        return f"~ link → {new.get('target')}{where(new.get('part'))}: label {short(old.get('text'))} → {short(new.get('text'))}"
    return None


def form_of(entry: Entry) -> Entry:
    """A field's legacy form state (checkbox or dropdown), or {} for any other field."""
    form = entry.get("form")
    return form if isinstance(form, dict) else {}


def field_view(fields: Sequence[Entry]) -> list[Entry]:
    """Fields without a form field's name, which is not compared.

    Metadata written before names were left out (#184) still records one; ignoring it means
    comparing such metadata with new metadata reports no field change when only the name differs.
    """
    return [{**entry, "form": {k: v for k, v in form.items() if k != "name"}}
            if isinstance(form := entry.get("form"), dict) and "name" in form else entry for entry in fields]


def field_label(entry: Entry) -> str:
    """The field's command, such as FORMCHECKBOX."""
    return entry.get("command") or "empty"


def form_state(form: Entry) -> str:
    """A checkbox's state or a dropdown's selected entry, as the review words it."""
    if form.get("type") == "checkbox":
        return "checked" if form.get("checked") else "unchecked"
    selected = form.get("selected")
    return short(selected) if isinstance(selected, str) else "(no entry selected)"


def describe_field(entry: Entry, position: int) -> str:
    form = form_of(entry)
    state = f": {form_state(form)}" if form.get("type") in ("checkbox", "dropdown") else ""
    return f"field {position + 1} ({field_label(entry)}) in {entry.get('part')}{state}"


def change_field(old: Entry, new: Entry, _: int, j: int) -> str | None:
    if only_differs(old, new, "sha256"):
        return f"~ field {j + 1} ({field_label(new)}) in {new.get('part')}: instruction changed"
    if only_differs(old, new, "form"):
        a, b = form_of(old), form_of(new)
        # A form field whose kind changed, or that gained or lost its form data, is removed and added.
        if not only_differs(a, b, "checked", "entries", "selected") or a.get("type") not in ("checkbox", "dropdown"):
            return None
        details = []
        if a.get("entries") != b.get("entries"):
            details.append("entries changed")
        if (a.get("checked"), a.get("selected")) != (b.get("checked"), b.get("selected")):
            details.append(f"{form_state(a)} → {form_state(b)}")
        if details:
            return f"~ field {j + 1} ({field_label(new)}) in {new.get('part')}: " + "; ".join(details)
    return None


# Alt text metadata keys and how the review names them.
ALT_TEXT = (("alt", "alt text"), ("alt_title", "alt title"))


def describe_image(entry: Entry, position: int) -> str:
    # An image can hold both an embedded copy (sha256/bytes) and an external link (target).
    sources = []
    if "sha256" in entry:
        sha = entry["sha256"]
        sources.append("with a missing media part" if sha is None else f"{entry.get('bytes')} bytes, sha256 {sha[:12]}")
    if "target" in entry:
        sources.append(f"linked to {entry['target']}")
    labels = [f"{name} {short(entry[key])}" for key, name in ALT_TEXT if entry.get(key)]
    return f"image {position + 1} ({entry.get('part')}): {', '.join(sources) or 'no source'}" + "".join(
        f", {label}" for label in labels)


def alt_value(entry: Entry, key: str) -> str:
    value = entry.get(key)
    return short(value) if value else "(none)"


def change_image(old: Entry, new: Entry, _: int, j: int) -> str | None:
    """Word a hash, link or alt text change of one image; anything else falls back to removed/added."""
    if old.get("part") != new.get("part") or ("sha256" in old) != ("sha256" in new):
        return None
    details = []
    if (old.get("sha256"), old.get("bytes")) != (new.get("sha256"), new.get("bytes")):
        if None in (old.get("sha256"), new.get("sha256")):
            return None  # a media part went missing or appeared: describe both sides in full
        details.append("replaced")
    if old.get("target") != new.get("target"):
        details.append(f"link changed: {old.get('target') or '(none)'} → {new.get('target') or '(none)'}")
    details += [f"{name}: {alt_value(old, key)} → {alt_value(new, key)}"
                for key, name in ALT_TEXT if old.get(key) != new.get(key)]
    return f"~ image {j + 1} ({new.get('part')}) " + "; ".join(details) if details else None


# Object kinds shown under "Equations and symbols"; every other kind (chart, diagram,
# embedded object, imported chunk, WordArt) is shown under "Charts, diagrams and embedded objects".
FORMULA_KINDS = frozenset({"equation", "symbol"})


def objects_of(metadata: Entry, formulas: bool) -> list[Entry]:
    """The ``objects`` entries of one section: equations and symbols, or every other kind."""
    return [e for e in metadata.get("objects", []) if (e.get("kind") in FORMULA_KINDS) == formulas]


def numbered_objects(objects: Sequence[Entry]) -> list[Entry]:
    """Objects, each with its 1-based number among its own kind."""
    counts: Counter[str] = Counter()
    result = []
    for entry in objects:
        counts[entry.get("kind", "")] += 1
        result.append({**entry, "number": counts[entry.get("kind", "")]})
    return result


def unnumbered(entry: Entry) -> str:
    """An object's identity for alignment: its number shifts when an earlier one is added."""
    return canonical({k: v for k, v in entry.items() if k != "number"})


def symbol_char(entry: Entry) -> str:
    return f"{entry.get('char') or '(no char)'} ({entry.get('font') or 'no font'})"


def describe_object(entry: Entry, _: int) -> str:
    kind = entry.get("kind")
    label = f"{kind} {entry.get('number')} ({entry.get('part')})"
    if kind == "symbol":
        return f"{label}: {symbol_char(entry)}"
    if kind == "equation":
        return f"{label}, sha256 {str(entry.get('sha256'))[:12]}"
    return label


def one_spaced(value: Any) -> str:
    """Document-controlled text on one line, so it cannot start a line of its own in a text report."""
    return " ".join(str(value).split())


def part_label(entry: Entry) -> str:
    """"chart 1 (word/document.xml)", with an embedded object's ProgID before the part."""
    prog_id = one_spaced(entry.get("prog_id") or "")
    place = f"{prog_id}, {entry.get('part')}" if prog_id else entry.get("part")
    return f"{entry.get('kind')} {entry.get('number')} ({place})"


def describe_part_object(entry: Entry, _: int) -> str:
    if entry.get("kind") == "WordArt":
        return f"{part_label(entry)}: {short(entry.get('text'))}"
    sources = []
    if "sha256" in entry:
        sha = entry["sha256"]
        sources.append("with a missing part" if sha is None else f"sha256 {sha[:12]}")
    if "target" in entry:
        sources.append(f"linked to {one_spaced(entry['target'])}")
    return f"{part_label(entry)}: {', '.join(sources) or 'no source'}"


def change_part_object(old: Entry, new: Entry, _: int, __: int) -> str | None:
    """Word a content change of one chart, diagram, embedded object or imported chunk.

    Only a hash change between two present parts, or a WordArt text change, is an edit;
    anything else falls back to removed/added.
    """
    if old.get("kind") == new.get("kind") == "WordArt" and only_differs(old, new, "text", "number"):
        return f"~ {part_label(new)}: {short(old.get('text'))} → {short(new.get('text'))}"
    if None in (old.get("sha256"), new.get("sha256")) or not only_differs(old, new, "sha256", "number"):
        return None
    return f"~ {part_label(new)} changed"


def change_object(old: Entry, new: Entry, _: int, __: int) -> str | None:
    """Word an edit to one equation or symbol; anything else falls back to removed/added."""
    if old.get("kind") != new.get("kind") or old.get("part") != new.get("part"):
        return None
    label = f"{new.get('kind')} {new.get('number')} ({new.get('part')})"
    if new.get("kind") == "equation" and only_differs(old, new, "sha256", "number"):
        return f"~ {label} changed"
    if new.get("kind") == "symbol" and only_differs(old, new, "font", "char", "number"):
        return f"~ {label}: {symbol_char(old)} → {symbol_char(new)}"
    return None


def describe_level(level: Entry) -> str:
    return f'{level.get("format")} "{level.get("text")}" from {level.get("start")}'


def describe_list(entry: Entry, _: int) -> str:
    levels = "; ".join(f"level {lv.get('level')} {describe_level(lv)}" for lv in entry.get("levels", []))
    return f"list {entry.get('list')} ({entry.get('part')}): {levels}"


def change_list(old: Entry, new: Entry, _: int, __: int) -> str | None:
    if not only_differs(old, new, "levels"):
        return None
    before = {lv.get("level"): lv for lv in old.get("levels", [])}
    after = {lv.get("level"): lv for lv in new.get("levels", [])}
    details = []
    for number in sorted(before.keys() | after.keys()):
        a, b = before.get(number), after.get(number)
        if a == b:
            continue
        if a is None or b is None:
            details.append(f"level {number} {'added' if a is None else 'removed'}: {describe_level(b or a or {})}")
            continue
        parts = []
        if a.get("format") != b.get("format"):
            parts.append(f"{a.get('format')} → {b.get('format')}")
        if a.get("text") != b.get("text"):
            parts.append(f'level text "{a.get("text")}" → "{b.get("text")}"')
        if a.get("start") != b.get("start"):
            parts.append(f"start {a.get('start')} → {b.get('start')}")
        details.append(f"level {number}: " + "; ".join(parts))
    return f"~ list {new.get('list')} " + "; ".join(details)


def describe_run(entry: Entry, _: int) -> str:
    items = entry.get("items")
    return (f"{items} item{'s' if items != 1 else ''} in list {entry.get('list')} level {entry.get('level')}"
            f" ({entry.get('part')})")


def change_run(old: Entry, new: Entry, _: int, __: int) -> str | None:
    if only_differs(old, new, "items"):
        return f"~ list {new.get('list')} level {new.get('level')} ({new.get('part')}): {old.get('items')} → {new.get('items')} items"
    if only_differs(old, new, "level"):
        return (f"~ {new.get('items')} item{'s' if new.get('items') != 1 else ''} of list {new.get('list')}"
                f" ({new.get('part')}) moved from level {old.get('level')} to level {new.get('level')}")
    return None


# Strikethrough, superscript and subscript


def formatted(entry: Entry) -> str:
    """'"5" after "The dose is 10"': a formatting entry's text, with its context when it has one."""
    before = entry.get("before")
    return short(entry.get("text")) + (f" after {short(before)}" if before else "")


def describe_formatting(entry: Entry, _: int) -> str:
    return f"{one_spaced(entry.get('kind'))}{where(entry.get('part'))}: {formatted(entry)}"


def change_formatting(old: Entry, new: Entry, _: int, __: int) -> str | None:
    """Word the same text in the same place changing kind, such as superscript → subscript, or
    one span whose text or context alone changed, such as an edit just before a superscript."""
    if only_differs(old, new, "kind"):
        return (f"~ {formatted(new)}{where(new.get('part'))}: "
                f"{one_spaced(old.get('kind'))} → {one_spaced(new.get('kind'))}")
    if only_differs(old, new, "text", "before"):
        return f"~ {one_spaced(new.get('kind'))}{where(new.get('part'))}: {formatted(old)} → {formatted(new)}"
    return None


@dataclass
class Section:
    """One report section after the prose diff (moved prose, invisible changes or metadata): a title
    and its lines, each a self-contained statement, or in a ``nested`` section a statement and the
    indented lines under it."""

    title: str
    lines: list[str]
    inline: bool = False  # a single summary line, printed as "Title: line" in text
    nested: bool = False  # a line indented two spaces belongs to the line above it (moved prose)
    count: int | None = None  # how many things the section lists, when not one per line

    @property
    def size(self) -> int:
        """How many things the section lists: ``count``, or one per line."""
        return len(self.lines) if self.count is None else self.count


@dataclass
class Report:
    """What changed, independent of how it is printed."""

    diff: list[str]  # the prose diff with its cap note; empty when the prose is unchanged
    sections: list[Section]
    warnings: list[str]  # coverage warnings of either side, sorted
    changed: bool


def notice(title: str, lines: list[str], differs: bool) -> Section | None:
    if lines:
        return Section(title, lines)
    # The data differs but no entry could be described: never report "no changes".
    return Section(title, ["metadata changed (could not match entries one-to-one)"], inline=True) if differs else None


def build(old: Extraction, new: Extraction, marks: bool = False) -> Report:
    """Compare two extractions; render the result with ``text`` or ``markdown``.

    ``marks`` marks the changed words of replaced prose lines that pair up (``--word-diff``).
    """
    a, b = old.metadata, new.metadata
    old_review, new_review = a.get("review", []), b.get("review", [])
    old_comments = [e for e in old_review if e.get("kind") == "comment"]
    new_comments = [e for e in new_review if e.get("kind") == "comment"]
    old_tracked = [e for e in old_review if e.get("kind") != "comment"]
    new_tracked = [e for e in new_review if e.get("kind") != "comment"]
    old_warnings, new_warnings = a.get("warnings", []), b.get("warnings", [])
    old_fields, new_fields = field_view(a.get("fields", [])), field_view(b.get("fields", []))
    # Both object sections can be unchanged while their entries moved past each other, e.g. a
    # block-level equation moved across a chart: never report "no changes" then.
    objects_moved = (a.get("objects", []) != b.get("objects", [])
                     and all(objects_of(a, kind) == objects_of(b, kind) for kind in (True, False)))
    old_lines, new_lines = old.prose.splitlines(), new.prose.splitlines()
    # One alignment for the diff and the sections that cite its line numbers.
    matcher = alignment(old_lines, new_lines, marks) if old.prose != new.prose else None
    spans = moves(old_lines, new_lines, matcher.get_opcodes()) if matcher is not None else []
    moved, blocks = moved_lines(old_lines, new_lines, matcher, marks, spans) if matcher is not None else ([], 0)
    invisible = invisible_lines(old.prose, new.prose, marks, matcher, spans)
    found = [
        Section(MOVED, moved, nested=True, count=blocks) if moved else None,
        Section("Invisible changes", invisible) if invisible else None,
        notice("Comments", comments_section(old_comments, new_comments), old_comments != new_comments),
        notice("Tracked changes", entries_section(old_tracked, new_tracked, describe_tracked),
               old_tracked != new_tracked),
        notice("Hyperlinks", entries_section(a.get("hyperlinks", []), b.get("hyperlinks", []),
                                             describe_link, change_link),
               a.get("hyperlinks") != b.get("hyperlinks")),
        notice("Fields", entries_section(old_fields, new_fields, describe_field, change_field),
               old_fields != new_fields),
        notice("Images", entries_section(a.get("images", []), b.get("images", []), describe_image, change_image),
               a.get("images") != b.get("images")),
        notice("Equations and symbols",
               entries_section(numbered_objects(objects_of(a, True)), numbered_objects(objects_of(b, True)),
                               describe_object, change_object, unnumbered),
               objects_of(a, True) != objects_of(b, True)),
        notice(FORMATTING, entries_section(a.get("formatting", []), b.get("formatting", []),
                                          describe_formatting, change_formatting),
               a.get("formatting") != b.get("formatting")),
        notice("Charts, diagrams and embedded objects",
               entries_section(numbered_objects(objects_of(a, False)), numbered_objects(objects_of(b, False)),
                               describe_part_object, change_part_object, unnumbered),
               objects_of(a, False) != objects_of(b, False)),
        Section("Objects", ["equations or symbols moved relative to charts, diagrams or embedded objects"],
                inline=True) if objects_moved else None,
        notice("Lists", entries_section(a.get("lists", []), b.get("lists", []), describe_list, change_list)
               + entries_section(a.get("list_runs", []), b.get("list_runs", []), describe_run, change_run),
               (a.get("lists"), a.get("list_runs")) != (b.get("lists"), b.get("list_runs"))),
        notice("Warnings", [f"- removed: {w}" for w in old_warnings if w not in new_warnings]
               + [f"+ added: {w}" for w in new_warnings if w not in old_warnings],
               old_warnings != new_warnings),
    ]
    known = {"review", "hyperlinks", "fields", "images", "objects", "formatting", "lists", "list_runs", "warnings"}
    sections = [s for s in found if s is not None]
    sections += [Section("Metadata", [f"{key} changed"], inline=True)
                 for key in sorted((a.keys() | b.keys()) - known) if a.get(key) != b.get(key)]
    changed = bool(sections) or old.prose != new.prose
    return Report(prose_diff(old.prose, new.prose, marks, matcher), sections,
                  sorted(set(old_warnings) | set(new_warnings)), changed)


def text(report: Report) -> str:
    """The plain-text report body (everything after the header line)."""
    blocks = [["Prose:", *report.diff] if report.diff else ["Prose: no changes"]]
    blocks += [[f"{s.title}: {s.lines[0]}"] if s.inline else [f"{s.title}:", *s.lines] for s in report.sections]
    if report.changed:
        if report.warnings:
            blocks.append([f"{COVERAGE}:", *(f"  {w}" for w in report.warnings)])
        blocks.append([CLOSING])
    else:
        blocks.append([CAVEAT])
    return "\n\n".join("\n".join(block) for block in blocks) + "\n"


def review(old: Extraction, new: Extraction) -> tuple[str, bool]:
    """Return the plain-text report body (everything after the header line) and whether anything differs."""
    report = build(old, new)
    return text(report), report.changed


# Markdown

# Characters escaped wherever they appear: emphasis, code, links and images, headings
# (including a closing "#" sequence), tables, GFM strikethrough, and math. ":" and "@"
# (and the dot of "www.") stop GFM's autolink extension from taking a URL or address
# with its escapes still in it; GitHub then links the unescaped text it renders.
MARKDOWN_SPECIAL = frozenset("\\`*_[]!#|~$:@")
# GFM links a "www." at the start or after whitespace, "*", "_", "~" or "(". Escape its dot
# after anything but a letter or digit: "_" is a word character, so "\b" would miss "_www.".
WWW = re.compile(r"(?<![^\W_])(www)\.", re.IGNORECASE)
# Raw HTML and entity references are written as entities.
MARKDOWN_ENTITIES = {"<": "&lt;", ">": "&gt;", "&": "&amp;"}
LINE_BREAK = re.compile(r"\r\n?|\n")


def one_line(value: str) -> str:
    """``value`` with CommonMark line endings replaced by spaces, so it cannot start a new block."""
    return LINE_BREAK.sub(" ", value)


def escape(value: str) -> str:
    """``value`` as inline Markdown text that renders literally on one line."""
    value = one_line(value).strip()
    result = "".join(MARKDOWN_ENTITIES.get(c) or ("\\" + c if c in MARKDOWN_SPECIAL else c) for c in value)
    result = WWW.sub(r"\1\\.", result)
    # A leading marker would start a list, quote or setext underline: escape it too.
    return re.sub(r"^([-+=>])|^(\d+)([.)])", lambda m: f"\\{m[1]}" if m[1] else f"{m[2]}\\{m[3]}", result)


def longest_backticks(value: str) -> int:
    return max((len(run) for run in re.findall(r"`+", value)), default=0)


def code(value: str) -> str:
    """``value`` as a code span: delimited by a longer backtick run than any inside it."""
    value = one_line(value)
    ticks = "`" * (longest_backticks(value) + 1)
    pad = " " if value[:1] in ("`", " ") or value[-1:] in ("`", " ") else ""
    return f"{ticks}{pad}{value}{pad}{ticks}"


def bullet(line: str) -> str:
    """A list item for one text-format line, with its -/~/+ marker kept visible."""
    if line[:2] in ("- ", "~ ", "+ "):
        return f"- `{line[0]}` {escape(line[2:])}"
    return f"- {escape(line)}"


def bullets(section: Section) -> str:
    """A section's lines as a list; in a nested section, the indented lines under a line are a
    fenced diff inside its list item, fenced so that document text cannot close it."""
    if not section.nested:
        return "\n".join(map(bullet, section.lines))
    items: list[tuple[str, list[str]]] = []
    for line in section.lines:
        if line.startswith("  ") and items:
            items[-1][1].append(line[2:])
        else:
            items.append((line, []))
    result = []
    for line, under in items:
        result.append(bullet(line))
        if under:
            fence = "`" * max(3, longest_backticks("\n".join(under)) + 1)
            result += [f"  {row}" for row in (f"{fence}diff", *under, fence)]
    return "\n".join(result)


def markdown(report: Report, old: str, new: str, title: str | None = None) -> str:
    """The whole report, header included, as CommonMark that renders document text literally.

    ``title``, if given, is the heading's Markdown in place of "Review: `OLD` → `NEW`".
    """
    blocks = [f"## {title}" if title is not None else f"## Review: {code(old)} → {code(new)}"]
    if report.diff:
        # A fence longer than any backtick run inside cannot be closed by document text.
        fence = "`" * max(3, longest_backticks("\n".join(report.diff)) + 1)
        blocks += ["### Prose", "\n".join([f"{fence}diff", *report.diff, fence])]
    else:
        blocks.append("Prose: no changes")
    for section in report.sections:
        blocks += [f"### {escape(section.title)}", bullets(section)]
    if report.changed:
        if report.warnings:
            blocks += [f"### {escape(COVERAGE)}", "\n".join(f"- {escape(w)}" for w in report.warnings)]
        blocks.append(escape(CLOSING))
    else:
        blocks.append(escape(CAVEAT))
    return "\n\n".join(blocks) + "\n"


# Conflicts (review --conflict)

NO_OVERLAP = "No prose line was changed on both sides."
BOTH_METADATA = "Review metadata changed on both sides"
OURS, THEIRS = "Ours (base → stage 2)", "Theirs (base → stage 3)"
# How each operation fills the stages, after the operation's name.
OPERATIONS = {
    "merge": "ours (stage 2) is HEAD, theirs (stage 3) is the branch being merged",
    "rebase": "ours (stage 2) is the branch being rebased onto, theirs (stage 3) is the commit being replayed",
    "cherry-pick": "base (stage 1) is the picked commit's parent, ours (stage 2) is HEAD, "
                   "theirs (stage 3) is the picked commit",
    "revert": "base (stage 1) is the reverted commit, ours (stage 2) is HEAD, theirs (stage 3) is its parent",
}
HEADS = {"merge": "MERGE_HEAD", "rebase": "REBASE_HEAD", "cherry-pick": "CHERRY_PICK_HEAD", "revert": "REVERT_HEAD"}

Hunk = tuple[int, int, int, int]  # base lines i1:i2 became side lines j1:j2


def hunks(base: list[str], side: list[str], marks: bool = False) -> list[Hunk]:
    """The changed blocks of ``side`` against ``base``, aligned as the prose diff aligns them (see ``alignment``)."""
    return [(i1, i2, j1, j2) for tag, i1, i2, j1, j2 in alignment(base, side, marks).get_opcodes() if tag != "equal"]


def touches(lo: int, hi: int, hunk: Hunk) -> bool:
    """Whether base lines lo:hi and the hunk's base lines share a line, or an insertion falls at or
    next to the other's lines (an insertion at the same base position counts)."""
    i1, i2 = hunk[:2]
    if lo == hi:
        return i1 <= lo <= i2
    if i1 == i2:
        return lo <= i1 <= hi
    return lo < i2 and i1 < hi


def side_range(lo: int, hi: int, changes: list[Hunk]) -> tuple[int, int]:
    """The side's lines that base lines lo:hi became, given the side's hunks within them, in order."""
    first, last = changes[0], changes[-1]
    return first[2] - (first[0] - lo), last[3] + (hi - last[1])


def overlaps(base: str, ours: str, theirs: str, marks: bool = False) -> list[str]:
    """One block of lines per base range that both base → ours and base → theirs changed, cut at
    MAX_DIFF_LINES with a note; empty when no prose line was changed on both sides.

    Each block names the base lines, then shows the base, ours and theirs lines. Changes of the two
    sides that share a base line, or an insertion at or next to the other's change, are one block.
    """
    b, o, t = base.splitlines(), ours.splitlines(), theirs.splitlines()
    tagged = sorted([(h, 0) for h in hunks(b, o, marks)] + [(h, 1) for h in hunks(b, t, marks)],
                    key=lambda x: (x[0][0], x[0][1], x[1]))
    # Sorted by base position, so each hunk either touches the last cluster or starts a new one.
    clusters: list[tuple[int, int, list[list[Hunk]]]] = []
    for hunk, side in tagged:
        if not clusters or not touches(clusters[-1][0], clusters[-1][1], hunk):
            clusters.append((hunk[0], hunk[1], [[], []]))
        lo, hi, members = clusters[-1]
        members[side].append(hunk)
        clusters[-1] = (lo, max(hi, hunk[1]), members)
    lines: list[str] = []
    for lo, hi, (mine, other) in clusters:
        if not (mine and other):
            continue
        sides = [o[slice(*side_range(lo, hi, mine))], t[slice(*side_range(lo, hi, other))]]
        if lo == hi:
            where_ = f"before base line {lo + 1}" if lo < len(b) else "at the end of the base"
        else:
            where_ = f"base line {lo + 1}" if hi - lo == 1 else f"base lines {lo + 1}–{hi}"
        same = " (the same change on both sides)" if sides[0] == sides[1] else ""
        lines.append(f"~ {where_}{same}:")
        for label, shown in (("base", b[lo:hi]), ("ours", sides[0]), ("theirs", sides[1])):
            lines += [f"  {label}:" + (f" {line}" if line else "") for line in shown] or [f"  {label}: (no lines)"]
    if len(lines) > MAX_DIFF_LINES:
        return [*lines[:MAX_DIFF_LINES], f"… {len(lines) - MAX_DIFF_LINES} more lines omitted"]
    return lines


@dataclass
class Conflict:
    """A three-way review of one conflicted document, independent of how it is printed."""

    overlaps: list[str]  # the "Both sides changed" lines; empty when no prose line was changed on both sides
    metadata: list[str]  # titles of the review metadata sections both sides changed
    ours: Report  # base → stage 2
    theirs: Report  # base → stage 3

    @property
    def changed(self) -> bool:
        return self.ours.changed or self.theirs.changed


def build_conflict(base: Extraction, ours: Extraction, theirs: Extraction, marks: bool = False) -> Conflict:
    """Compare both sides of a conflict with their base; render with ``conflict_text`` or ``conflict_markdown``."""
    mine, other = build(base, ours, marks), build(base, theirs, marks)
    # Invisible changes and moved prose are prose, already covered by the overlap; the rest are
    # metadata sections.
    theirs_titles = {s.title for s in other.sections}
    titles = list(dict.fromkeys(s.title for s in mine.sections
                                if s.title in theirs_titles and s.title not in ("Invisible changes", MOVED)))
    return Conflict(overlaps(base.prose, ours.prose, theirs.prose, marks), titles, mine, other)


ROLES = {1: "base", 2: "ours", 3: "theirs"}  # what each index stage holds


def stage_names(stages: Iterable[int]) -> str:
    """The stages present, as "stage 1: base, stage 2: ours"."""
    return ", ".join(f"stage {n}: {ROLES[n]}" for n in stages)


def operation_line(operation: tuple[str, str | None] | None) -> str | None:
    """The operation in progress, the commit it is applying, and what each stage holds; None without one."""
    if operation is None:
        return None
    kind, head = operation
    at = f" {HEADS[kind]} {head}" if head else ""
    return f"Operation: {kind}{at}; {OPERATIONS[kind]}"


def both_sides(conflict: Conflict) -> list[str]:
    """The summary lines after the overlap list: the metadata line, if any, then the closing caveat."""
    lines = [] if conflict.overlaps else [NO_OVERLAP]
    if conflict.metadata:
        lines.append(f"{BOTH_METADATA}: {', '.join(conflict.metadata)}")
    return [*lines, CLOSING]


def header_text(path: str, stages: Iterable[int], operation: tuple[str, str | None] | None) -> list[str]:
    """The first lines of a conflict report: the path and its stages, then the operation, if any."""
    doing = operation_line(operation)
    return [f"Conflict: {path} ({stage_names(stages)})", *([doing] if doing else [])]


def header_markdown(path: str, stages: Iterable[int], operation: tuple[str, str | None] | None) -> list[str]:
    """``header_text`` as Markdown blocks."""
    doing = operation_line(operation)
    return [f"## Conflict: {code(path)}", escape(f"Stages: {stage_names(stages)}"), *([escape(doing)] if doing else [])]


def conflict_text(conflict: Conflict, path: str, operation: tuple[str, str | None] | None = None) -> str:
    """The whole plain-text report: header, the changes on both sides, then each side's review."""
    blocks = [header_text(path, ROLES, operation)]
    if conflict.overlaps:
        blocks.append(["Both sides changed:", *conflict.overlaps])
    blocks.append(both_sides(conflict))
    text_blocks = ["\n".join(block) for block in blocks]
    text_blocks += [f"{OURS}: {path}\n\n{text(conflict.ours)}".rstrip("\n"),
                    f"{THEIRS}: {path}\n\n{text(conflict.theirs)}".rstrip("\n")]
    return "\n\n".join(text_blocks) + "\n"


def conflict_markdown(conflict: Conflict, path: str, operation: tuple[str, str | None] | None = None) -> str:
    """The whole report as CommonMark that renders document text literally."""
    blocks = header_markdown(path, ROLES, operation)
    if conflict.overlaps:
        fence = "`" * max(3, longest_backticks("\n".join(conflict.overlaps)) + 1)
        blocks += ["### Both sides changed", "\n".join([f"{fence}text", *conflict.overlaps, fence])]
    blocks += [escape(line) for line in both_sides(conflict)]
    blocks += [markdown(conflict.ours, "", "", f"{escape(OURS)}: {code(path)}").rstrip("\n"),
               markdown(conflict.theirs, "", "", f"{escape(THEIRS)}: {code(path)}").rstrip("\n")]
    return "\n\n".join(blocks) + "\n"


# A conflict with one stage missing: modify/delete or add/add.

DELETED = {2: "Ours (stage 2) deleted the document; theirs (stage 3) changed it.",
           3: "Theirs (stage 3) deleted the document; ours (stage 2) changed it."}
NO_BASE = ("Both sides added the document and there is no common base (no stage 1), "
           "so ours is compared with theirs directly.")
BETWEEN = "Ours → theirs (stage 2 → stage 3)"


@dataclass
class PartialConflict:
    """A conflict with two stages, as one report: modify/delete (the base and the side that kept the
    document, against it) or add/add (ours against theirs, with no base)."""

    stages: list[int]  # the stages present, in order
    note: str  # what happened to the document: which side deleted it, or that both added it
    title: str  # the report's label
    report: Report
    deleted: bool  # one side deleted the document, which is a change whatever the other side did

    @property
    def changed(self) -> bool:
        return self.deleted or self.report.changed


def build_partial(stages: dict[int, Extraction], marks: bool = False) -> PartialConflict:
    """Review a two-stage conflict; render with ``partial_text`` or ``partial_markdown``."""
    present = sorted(stages)
    if len(present) != 2:
        raise ValueError(f"expected two stages, got {present}")
    if 1 not in stages:
        return PartialConflict(present, NO_BASE, BETWEEN, build(stages[2], stages[3], marks), False)
    kept = present[1]
    report = build(stages[1], stages[kept], marks)
    return PartialConflict(present, DELETED[5 - kept], OURS if kept == 2 else THEIRS, report, True)


def partial_text(conflict: PartialConflict, path: str, operation: tuple[str, str | None] | None = None) -> str:
    """The whole plain-text report: header, what happened to the document, then the one review."""
    blocks = ["\n".join(header_text(path, conflict.stages, operation)), f"{conflict.note}\n{CLOSING}",
              f"{conflict.title}: {path}\n\n{text(conflict.report)}".rstrip("\n")]
    return "\n\n".join(blocks) + "\n"


def partial_markdown(conflict: PartialConflict, path: str, operation: tuple[str, str | None] | None = None) -> str:
    """The whole report as CommonMark that renders document text literally."""
    blocks = [*header_markdown(path, conflict.stages, operation), escape(conflict.note), escape(CLOSING),
              markdown(conflict.report, "", "", f"{escape(conflict.title)}: {code(path)}").rstrip("\n")]
    return "\n\n".join(blocks) + "\n"
