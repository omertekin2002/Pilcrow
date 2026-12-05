"""Pair removed and added DOCX documents that are likely the same document renamed.

Git's own rename detection compares whole packages, where the parts a template
supplies (styles, theme, settings) dominate, so it pairs a deleted document with
an unrelated new one built from the same template. Here a pair is either the
same file (an identical blob) or an inference from the body prose, made only
when the evidence is strong and unambiguous. A similarity pair is never called a
rename as a fact; callers say the two documents were removed and added, and
compared as a likely rename.

Pure: no output and no Git. Callers supply each candidate's blob ID, if known,
and how to read it; an extraction is read only when the similarity step needs it.
``pilcrow review --all`` and the Action's job summary both pair through
``listed`` and word a pair with ``IDENTICAL``, ``LIKELY``, ``evidence`` and
``heading``, so the two always agree.
"""

from __future__ import annotations

import functools
import re
from collections import Counter
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, field
from fractions import Fraction

from .extract import Extraction
from .review import STRUCTURAL_LINE, code

# Similarity pairing is skipped when more than this many removed, or added, documents
# are left after exact matching: every one would have to be extracted.
MAX_CANDIDATES = 50
# A similarity pair needs at least this many distinct body lines in common,
MIN_SHARED_LINES = 2
# a character-weighted Jaccard score of at least this,
MIN_SCORE = Fraction(3, 5)
# and must beat the runner-up for each of its two documents by at least this much.
MIN_MARGIN = Fraction(3, 20)

# The opening line of a header or footer block, as extract() writes it: [Header],
# [First-page footer], ...; the block runs to the matching [/...] line.
HEADER_FOOTER = re.compile(r"\[((?:Header|Footer)|(?:First|Even)-page (?:header|footer))\]")

# How a pair is worded: an identical blob is a rename of the same file; a similarity
# pair is never called a rename as a fact.
IDENTICAL = "identical file"
LIKELY = "removed and added; compared as a likely rename"


@dataclass
class Candidate:
    """A removed or added document: its path, its blob ID if known, and how to read it.

    ``load`` may raise anything; the candidate is then unreadable and never paired.
    """

    path: str
    blob: str | None
    load: Callable[[], Extraction]
    extraction: Extraction | None = field(default=None, repr=False)

    def read(self) -> Extraction:
        """The candidate's extraction, read once; raises whatever ``load`` raises."""
        if self.extraction is None:
            self.extraction = self.load()
        return self.extraction


@dataclass(frozen=True)
class Pair:
    """A removed document paired with an added one.

    ``identical`` pairs share a blob and carry no extractions. Similarity pairs
    carry both extractions, and ``shared`` of ``total`` distinct body lines in common.
    """

    removed: Candidate
    added: Candidate
    identical: bool
    shared: int = 0
    total: int = 0


@dataclass(frozen=True)
class Pairing:
    """The pairs, by the added path; the candidates left unpaired; and those that could not be read."""

    pairs: list[Pair]
    removed: list[Candidate]
    added: list[Candidate]
    unreadable: list[tuple[Candidate, Exception]]


def body_lines(prose: str) -> frozenset[str]:
    """The distinct non-blank prose lines of the body: not inside header or footer blocks, not structural."""
    lines = prose.splitlines()
    result: set[str] = set()
    i = 0
    while i < len(lines):
        line = lines[i]
        opening = HEADER_FOOTER.fullmatch(line)
        if opening is not None:
            closing = f"[/{opening[1]}]"
            end = next((j for j in range(i + 1, len(lines)) if lines[j] == closing), None)
            if end is not None:
                i = end + 1
                continue
        if line.strip() and not STRUCTURAL_LINE.fullmatch(line):
            result.add(line)
        i += 1
    return frozenset(result)


def weight(lines: frozenset[str]) -> int:
    """The number of characters in ``lines``."""
    return sum(len(line) for line in lines)


def score(old: frozenset[str], new: frozenset[str]) -> Fraction:
    """Character-weighted Jaccard similarity of two line sets; 0 when both are empty."""
    union = weight(old | new)
    return Fraction(weight(old & new), union) if union else Fraction(0)


def pair(removed: Sequence[Candidate], added: Sequence[Candidate]) -> Pairing:
    """Pair removed with added documents: identical blobs first, then body-prose similarity.

    A blob ID that occurs exactly once among the removed and once among the added
    pairs those two. For what is left, unless more than ``MAX_CANDIDATES`` remain
    on either side, every candidate is read; one that cannot be read is listed
    in ``unreadable`` and is not a candidate. A removed and an added document
    pair when they share at least ``MIN_SHARED_LINES`` body lines, score at
    least ``MIN_SCORE``, each is the other's strictly unique best, and that
    score beats the runner-up of each by at least ``MIN_MARGIN`` (a document
    with no other candidate has no runner-up). The result is deterministic:
    candidates are taken in path order.
    """
    removed = sorted(removed, key=lambda c: c.path)
    added = sorted(added, key=lambda c: c.path)
    pairs: list[Pair] = []
    unreadable: list[tuple[Candidate, Exception]] = []
    old_ids = Counter(c.blob for c in removed if c.blob)
    new_ids = Counter(c.blob for c in added if c.blob)
    by_blob = {c.blob: c for c in removed if c.blob and old_ids[c.blob] == 1}
    left_added: list[Candidate] = []
    for candidate in added:
        match = by_blob.pop(candidate.blob, None) if candidate.blob and new_ids[candidate.blob] == 1 else None
        if match is None:
            left_added.append(candidate)
        else:
            pairs.append(Pair(match, candidate, identical=True))
    matched = {id(p.removed) for p in pairs}
    left_removed = [c for c in removed if id(c) not in matched]
    if left_removed and left_added and len(left_removed) <= MAX_CANDIDATES and len(left_added) <= MAX_CANDIDATES:
        lines: dict[int, frozenset[str]] = {}
        for candidate in (*left_removed, *left_added):
            try:
                lines[id(candidate)] = body_lines(candidate.read().prose)
            except Exception as exc:  # any failure only means it is not a candidate
                unreadable.append((candidate, exc))
        olds = [c for c in left_removed if id(c) in lines]
        news = [c for c in left_added if id(c) in lines]
        scores = {(i, j): score(lines[id(old)], lines[id(new)])
                  for i, old in enumerate(olds) for j, new in enumerate(news)}
        for j, new in enumerate(news):
            column = sorted((scores[i, j] for i in range(len(olds))), reverse=True)
            if not column:
                continue
            best = column[0]
            winners = [i for i in range(len(olds)) if scores[i, j] == best]
            if len(winners) != 1:
                continue
            i = winners[0]
            old = olds[i]
            row = sorted((scores[i, k] for k in range(len(news))), reverse=True)
            if row[0] != best or row[1:2] == [best]:
                continue  # not old's strictly unique best
            shared = lines[id(old)] & lines[id(new)]
            if (len(shared) < MIN_SHARED_LINES or best < MIN_SCORE
                    or any(best - runner < MIN_MARGIN for runner in (*column[1:2], *row[1:2]))):
                continue
            pairs.append(Pair(old, new, identical=False, shared=len(shared),
                              total=len(lines[id(old)] | lines[id(new)])))
        paired = {id(p.added) for p in pairs} | {id(p.removed) for p in pairs}
        left_removed = [c for c in left_removed if id(c) not in paired]
        left_added = [c for c in left_added if id(c) not in paired]
    pairs.sort(key=lambda p: p.added.path)
    return Pairing(pairs, left_removed, left_added, unreadable)


def listed(listing: Sequence[tuple[str, str]], ids: Mapping[str, str],
           old: Callable[[str], Extraction], new: Callable[[str], Extraction]) -> Pairing | None:
    """Pair the removed (D) and added (A) documents of a ``files.changed`` listing, or None.

    ``ids`` maps paths to blob IDs where known; ``old`` reads a removed path from
    the old side and ``new`` an added path from the new side, and may raise.
    Without both a removed and an added document nothing is read and the result
    is None.
    """
    removed = [path for letter, path in listing if letter == "D"]
    added = [path for letter, path in listing if letter == "A"]
    if not (removed and added):
        return None
    return pair([Candidate(path, ids.get(path), functools.partial(old, path)) for path in removed],
                [Candidate(path, ids.get(path), functools.partial(new, path)) for path in added])


def evidence(found: Pair) -> str:
    """A similarity pair's evidence: how many of its distinct body lines the two documents share."""
    return f"{found.shared} of {found.total} distinct body lines shared"


def heading(found: Pair, old: str, new: str) -> str:
    """The Markdown heading of a similarity pair's report, with ``old`` and ``new`` naming its sides."""
    return f"Review: {code(old)} → {code(new)} ({LIKELY}: {evidence(found)})"
