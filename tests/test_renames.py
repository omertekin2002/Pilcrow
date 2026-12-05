"""``pilcrow.renames``: pairing a removed and an added DOCX as a likely rename.

Unit tests of the pure helper with in-memory extractions; the CLI form is tested
in ``test_review_all.py``. Run with ``python -m unittest discover -s tests -v``.
"""

from __future__ import annotations

import unittest
from fractions import Fraction

from pilcrow import renames
from pilcrow.extract import Extraction
from pilcrow.renames import Candidate, Pairing, body_lines, pair, score


def line(tag: str, length: int) -> str:
    """A distinct prose line of exactly ``length`` characters."""
    assert len(tag) < length
    return (tag + " " + "x" * length)[:length]


def doc(path: str, *lines: str, blob: str | None = None) -> Candidate:
    prose = "\n\n".join(lines) + "\n"
    return Candidate(path, blob, lambda: Extraction(prose, {}))


def broken(path: str, blob: str | None = None) -> Candidate:
    def load() -> Extraction:
        raise ValueError("cannot read DOCX")
    return Candidate(path, blob, load)


def never(path: str, blob: str | None = None) -> Candidate:
    def load() -> Extraction:
        raise AssertionError(f"{path} must not be read")
    return Candidate(path, blob, load)


def names(pairing: Pairing) -> list[tuple[str, str, bool]]:
    return [(p.removed.path, p.added.path, p.identical) for p in pairing.pairs]


A, B, C = line("alpha", 40), line("beta", 40), line("gamma", 10)


class BodyLinesTests(unittest.TestCase):
    def test_headers_footers_blank_and_structural_lines_are_left_out(self) -> None:
        prose = ("[Header]\n\nCompany letterhead\n\n[/Header]\n\n"
                 "[First-page footer]\n\nPage one\n\n[/First-page footer]\n\n"
                 "Body text.\n\n[Table]\n\n| a | b |\n\n[/Table]\n\n(empty)\n\n   \n\n"
                 "Body text.\n\n[Even-page header]\n\nEven\n\n[/Even-page header]\n\n"
                 "[Footer]\n\n(empty)\n\n[/Footer]\n")
        self.assertEqual(body_lines(prose), frozenset({"Body text.", "| a | b |"}))

    def test_an_unclosed_header_marker_does_not_hide_the_body(self) -> None:
        self.assertEqual(body_lines("[Header]\n\nBody one.\n\nBody two.\n"), frozenset({"Body one.", "Body two."}))

    def test_score_is_character_weighted_jaccard(self) -> None:
        self.assertEqual(score(frozenset({"aa", "bbbb"}), frozenset({"bbbb", "c"})), Fraction(4, 7))
        self.assertEqual(score(frozenset(), frozenset()), 0)


class PairTests(unittest.TestCase):
    def test_an_identical_blob_pairs_without_reading_either_side(self) -> None:
        result = pair([never("old.docx", "1" * 40)], [never("new.docx", "1" * 40)])
        self.assertEqual(names(result), [("old.docx", "new.docx", True)])
        self.assertEqual((result.removed, result.added, result.unreadable), ([], [], []))

    def test_a_blob_on_two_added_or_two_removed_paths_pairs_nothing(self) -> None:
        same = "2" * 40
        result = pair([doc("old.docx", A, B, blob=same)],
                      [doc("copy 1.docx", A, B, blob=same), doc("copy 2.docx", A, B, blob=same)])
        self.assertEqual(result.pairs, [])
        self.assertEqual([c.path for c in result.added], ["copy 1.docx", "copy 2.docx"])
        result = pair([doc("one.docx", A, B, blob=same), doc("two.docx", A, B, blob=same)],
                      [doc("new.docx", A, B, blob=same)])
        self.assertEqual(result.pairs, [])

    def test_an_edit_pairs_by_similarity_with_its_evidence(self) -> None:
        result = pair([doc("a.docx", A, B, C, "Old sentence.")],
                      [doc("a v2.docx", A, B, C, "New sentence."), doc("other.docx", "Unrelated.", "Text.")])
        (found,) = result.pairs
        self.assertEqual((found.removed.path, found.added.path, found.identical), ("a.docx", "a v2.docx", False))
        self.assertEqual((found.shared, found.total), (3, 5))
        self.assertIsNotNone(found.removed.extraction)
        self.assertEqual([c.path for c in result.added], ["other.docx"])

    def test_min_score_boundary(self) -> None:
        shared = (line("s1", 30), line("s2", 30))
        at = pair([doc("old.docx", *shared, line("o", 20))], [doc("new.docx", *shared, line("n", 20))])
        self.assertEqual(len(at.pairs), 1)  # 60 / 100 = MIN_SCORE
        below = pair([doc("old.docx", *shared, line("o", 20))], [doc("new.docx", *shared, line("n", 21))])
        self.assertEqual(below.pairs, [])  # 60 / 101
        self.assertEqual(renames.MIN_SCORE, Fraction(3, 5))

    def test_min_shared_lines_boundary(self) -> None:
        one = pair([doc("old.docx", line("s", 90), line("o", 5))], [doc("new.docx", line("s", 90), line("n", 5))])
        self.assertEqual(one.pairs, [])  # 90 / 100, but one line
        two = pair([doc("old.docx", line("s1", 45), line("s2", 45), line("o", 5))],
                   [doc("new.docx", line("s1", 45), line("s2", 45), line("n", 5))])
        self.assertEqual(len(two.pairs), 1)
        self.assertEqual(renames.MIN_SHARED_LINES, 2)

    def test_min_margin_boundary_among_added_documents(self) -> None:
        # The best scores 90 / 100; the runner-up 90 / 120 (at the margin) or 90 / 119 (inside it).
        best = doc("best.docx", A, B, C, line("e", 10))
        at = pair([doc("old.docx", A, B, C)], [best, doc("runner.docx", A, B, C, line("g", 30))])
        self.assertEqual(names(at), [("old.docx", "best.docx", False)])
        best = doc("best.docx", A, B, C, line("e", 10))
        below = pair([doc("old.docx", A, B, C)], [best, doc("runner.docx", A, B, C, line("g", 29))])
        self.assertEqual(below.pairs, [])
        self.assertEqual([c.path for c in below.added], ["best.docx", "runner.docx"])
        self.assertEqual(renames.MIN_MARGIN, Fraction(3, 20))

    def test_min_margin_boundary_among_removed_documents(self) -> None:
        at = pair([doc("best.docx", A, B, C, line("e", 10)), doc("runner.docx", A, B, C, line("g", 30))],
                  [doc("new.docx", A, B, C)])
        self.assertEqual(names(at), [("best.docx", "new.docx", False)])
        below = pair([doc("best.docx", A, B, C, line("e", 10)), doc("runner.docx", A, B, C, line("g", 29))],
                     [doc("new.docx", A, B, C)])
        self.assertEqual(below.pairs, [])

    def test_a_tie_pairs_nothing(self) -> None:
        result = pair([doc("old.docx", A, B, C)],
                      [doc("one.docx", A, B, C, line("x", 10)), doc("two.docx", A, B, C, line("y", 10))])
        self.assertEqual(result.pairs, [])

    def test_a_lone_candidate_needs_only_the_floor(self) -> None:
        result = pair([doc("old.docx", A, B, line("o", 20))], [doc("new.docx", A, B, line("n", 20))])
        self.assertEqual(len(result.pairs), 1)  # 80 / 120 > MIN_SCORE, and there is no runner-up

    def test_two_renames_pair_independently(self) -> None:
        d, e = line("delta", 40), line("epsilon", 40)
        result = pair([doc("z old.docx", d, e, "Z one."), doc("a old.docx", A, B, "A one.")],
                      [doc("a new.docx", A, B, "A two."), doc("z new.docx", d, e, "Z two.")])
        self.assertEqual(names(result), [("a old.docx", "a new.docx", False), ("z old.docx", "z new.docx", False)])
        self.assertEqual(names(result), names(pair(
            [doc("a old.docx", A, B, "A one."), doc("z old.docx", d, e, "Z one.")],
            [doc("z new.docx", d, e, "Z two."), doc("a new.docx", A, B, "A two.")])))

    def test_more_than_max_candidates_skips_similarity(self) -> None:
        many = [never(f"old {n:02}.docx") for n in range(renames.MAX_CANDIDATES + 1)]
        result = pair(many, [never("new.docx")])
        self.assertEqual((result.pairs, len(result.removed), len(result.added)), ([], 51, 1))
        result = pair([never("old.docx")], [never(f"new {n:02}.docx") for n in range(51)])
        self.assertEqual(result.pairs, [])
        # Exact matches come first and do not count towards the cap.
        same = "3" * 40
        result = pair([*many[1:], never("same.docx", same)], [never("moved.docx", same)])
        self.assertEqual(names(result), [("same.docx", "moved.docx", True)])
        # At the cap, every candidate is read.
        result = pair([doc(f"old {n:02}.docx", f"Only in {n}.", f"Also only in {n}.") for n in range(49)]
                      + [doc("old.docx", A, B, C)], [doc("new.docx", A, B, C, "Edited.")])
        self.assertEqual(names(result), [("old.docx", "new.docx", False)])

    def test_an_unreadable_candidate_is_left_out(self) -> None:
        result = pair([doc("old.docx", A, B, C), broken("bad old.docx")], [doc("new.docx", A, B, C, "Edit.")])
        self.assertEqual(names(result), [("old.docx", "new.docx", False)])
        self.assertEqual([(c.path, str(exc)) for c, exc in result.unreadable], [("bad old.docx", "cannot read DOCX")])
        self.assertEqual([c.path for c in result.removed], ["bad old.docx"])
        result = pair([doc("old.docx", A, B, C)], [broken("bad.docx")])
        self.assertEqual((result.pairs, [c.path for c in result.added]), ([], ["bad.docx"]))

    def test_only_shared_headers_and_footers_pair_nothing(self) -> None:
        frame = ("[Header]", line("letterhead", 60), line("address", 60), "[/Header]",
                 "[Footer]", line("confidential", 60), "[/Footer]")
        result = pair([doc("old.docx", *frame, "First body.")], [doc("new.docx", *frame, "Second body.")])
        self.assertEqual(result.pairs, [])


if __name__ == "__main__":
    unittest.main()
