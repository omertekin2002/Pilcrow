"""Sentence segmentation: matches a naive oracle, in linear time.

Run with ``python -m unittest discover -s tests -v`` from the project root.
"""

from __future__ import annotations

import random
import re
import time
import unittest

from pilcrow.prose import (
    ABBREVIATIONS,
    BOUNDARY,
    NUMBER_ABBREVIATIONS,
    normalize,
    sentences,
)

# The abbreviation list before issue #54 added "cf" and "viz".
LEGACY_ABBREVIATIONS = ABBREVIATIONS - {"cf", "viz"}


def legacy_sentences(text: str) -> list[str]:
    """The algorithm before issue #26, kept verbatim with its abbreviation list.

    It is quadratic in the length of one line: every boundary copies the line up to
    that point and searches it for the token before the full stop. Its output is what
    companions exported before issue #54 contain.
    """
    result = []
    for line in text.split("\n"):
        line = normalize(line)
        start = 0
        for match in BOUNDARY.finditer(line):
            end = match.end()
            prefix = line[:match.start() + 1]
            token = re.search(r"([\w.]+)\.$", prefix)
            if token and (token[1].lower() in LEGACY_ABBREVIATIONS
                          or re.fullmatch(r"(?:[A-Za-z]\.)*[A-Za-z]", token[1])):
                continue
            result.append(line[start: end].strip())
            start = end
        if line[start:]:
            result.append(line[start:])
    return result


def roman(number: int) -> str:
    """``number`` (1-3999) as an uppercase Roman numeral."""
    digits = []
    for value, symbol in ((1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"),
                          (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")):
        count, number = divmod(number, value)
        digits.append(symbol * count)
    return "".join(digits)


# Issue #107: Roman paragraph numbers from 1 to 399, the ones without D or M.
ROMAN_LABELS = frozenset(roman(n) for n in range(1, 400)) | frozenset(roman(n).lower() for n in range(1, 400))


def is_paragraph_number(prefix: str) -> bool:
    """Whether ``prefix``, a line's text up to a boundary's whitespace, is only a typed paragraph number."""
    if prefix[:1] in {"(", "["}:
        prefix = prefix[1:]
    if not prefix.endswith("."):
        return False
    groups = prefix[:-1].split(".")
    if all(group and len(group) <= 3 and all(char in "0123456789" for char in group) for group in groups):
        return True
    return prefix[:-1] in ROMAN_LABELS


def reference_sentences(text: str, *, paragraph_numbers: bool = True) -> list[str]:
    """``legacy_sentences`` plus the rules of issues #54 and #107, written naively as an oracle.

    Each rule is a regex over the whole line before or after the boundary, not the
    linear scan ``sentences`` uses, so the two implementations stay independent. Without
    ``paragraph_numbers`` it is the algorithm before issue #107.
    """
    result = []
    for line in text.split("\n"):
        line = normalize(line)
        start = 0
        for match in BOUNDARY.finditer(line):
            end = match.end()
            prefix = line[:match.start() + 1]
            suffix = line[end:]
            token = re.search(r"([\w.]+)\.$", prefix)
            # Issue #107: a typed paragraph number at the start of the line keeps its text.
            if paragraph_numbers and is_paragraph_number(line[:end].rstrip()):
                continue
            # Rule 1: the next word starts lowercase.
            if re.match(r"\S", suffix) and suffix[0].islower():
                continue
            if token and (token[1].lower() in LEGACY_ABBREVIATIONS
                          or re.fullmatch(r"(?:[A-Za-z]\.)*[A-Za-z]", token[1])
                          # Rule 2: always joined.
                          or re.fullmatch(r"cf|viz", token[1], re.IGNORECASE)
                          # Rule 3: joined before a digit.
                          or (re.fullmatch(r"approx|ca|chap|ch|secs?|arts?|paras?|fn|nos|"
                                           r"jan|feb|mar|apr|jun|jul|aug|sept?|oct|nov|dec",
                                           token[1], re.IGNORECASE)
                              # Issue #100: a [SEQ] caption number joins like a digit, as do
                              # issue #103's [STYLEREF] and issue #109's [LISTNUM] and [AUTONUM…].
                              and re.match(r"\d|\[(?:SEQ|STYLEREF|LISTNUM|AUTONUM(?:LGL|OUT)?)\]", suffix))):
                continue
            result.append(line[start: end].strip())
            start = end
        if line[start:]:
            result.append(line[start:])
    return result


# Issue #54: each of these is one sentence (the legacy algorithm split each of them).
JOINED = [
    "See Art. 5 of the Act.",
    "As in para. 12 above.",
    "Under Sec. 3.2 we agree.",
    "See ch. 4 for more.",
    "Due Sept. 4 at noon.",
    "Since Jan. 2020 it grew.",
    "It is approx. 3 m long.",
    "There were ca. 40 people.",
    "Cf. Smith 2020 for details.",
    "She has a Ph.D. in physics.",
    "Acme Inc. was founded.",
    "Max. load is 5 kg.",
    "See p. 5 and nos. 3 and 4.",
    "Compare viz. Table 2 and CF. Jones.",
    "See Fn. 12 and chap. 3, secs. 4 and arts. 5-6, paras. 7 and 8.",
    "Dated Feb. 1, Mar. 2, Apr. 3, Jun. 4, Jul. 5, Aug. 6, Sep. 7, Oct. 8, Nov. 9 and DEC. 10.",
    "Une phrase. élégante suite.",
]

# Issue #107: each of these is one line (they were split after the typed paragraph number before).
NUMBERED = [
    "1. Introduction",
    "2.3. Methods and data",
    "4.2.1. Scope of work.",
    "IV. Results",
    "xii. The term",
    "CCCXCIX. The last one.",
    "XL. Forty.",
    "(1. First clause.",
    "[ii. Second clause.",
    "999. The Customer pays.",
]

# Exact output, including the splits issue #54 keeps.
EXPECTED = {
    "Acme Inc. She left.": ["Acme Inc.", "She left."],
    "It was Jan. Then it snowed.": ["It was Jan.", "Then it snowed."],
    "See Art. The rest.": ["See Art.", "The rest."],
    "One. Two.": ["One.", "Two."],
    "Really? Yes! Absolutely... Fine.": ["Really?", "Yes!", "Absolutely...", "Fine."],
    "He said “Stop.” Then he left.": ["He said “Stop.”", "Then he left."],
    "J. R. R. Tolkien wrote it. C. S. Lewis read it.": ["J. R. R. Tolkien wrote it.", "C. S. Lewis read it."],
    "Born in the U.S.A. in 1970. Moved to the U.K. later.": ["Born in the U.S.A. in 1970.", "Moved to the U.K. later."],
    "Absolutely... fine. Wait! what? Okay.": ["Absolutely... fine.", "Wait! what?", "Okay."],
    "Max. 5 kg. The rest.": ["Max.", "5 kg.", "The rest."],
    "Read ch. 4. Then ch. 5.": ["Read ch. 4.", "Then ch. 5."],
    "In Art. “5” and Sec. (3).": ["In Art.", "“5” and Sec.", "(3)."],
    "Done in Dec. 2. And May. 3 more.": ["Done in Dec. 2.", "And May.", "3 more."],
    "The unit is \u212a. Next.": ["The unit is \u212a.", "Next."],
    **{text: [text] for text in JOINED},
    # Issue #100: a caption number from a SEQ field reads [SEQ] and joins like the digits it stands for.
    "See Ch. [SEQ] and Sec. [SEQ] for nos. [SEQ] and 4.": ["See Ch. [SEQ] and Sec. [SEQ] for nos. [SEQ] and 4."],
    "Figure [SEQ]: Results. As Figure 4 shows, the rate rises.": ["Figure [SEQ]: Results.",
                                                                  "As Figure 4 shows, the rate rises."],
    "Fig. [SEQ]: Setup. Table [SEQ]. Next.": ["Fig. [SEQ]: Setup.", "Table [SEQ].", "Next."],
    # Only [SEQ] and [STYLEREF]: other field tokens and brackets still end a sentence after a number abbreviation.
    "It is approx. [PAGE] pages. See Ch. [1] next.": ["It is approx.", "[PAGE] pages.", "See Ch.", "[1] next."],
    # Issue #103: a chapter number from a STYLEREF field reads [STYLEREF] and joins the same way.
    "See Ch. [STYLEREF] for details.": ["See Ch. [STYLEREF] for details."],
    "See Sec. [STYLEREF]-[SEQ] and ch. [STYLEREF]. Next.": ["See Sec. [STYLEREF]-[SEQ] and ch. [STYLEREF].", "Next."],
    "Figure [STYLEREF]-[SEQ]: Setup. As Chap. [DATE] shows. See Ch. [STYLE] next.": [
        "Figure [STYLEREF]-[SEQ]: Setup.", "As Chap.", "[DATE] shows.", "See Ch.", "[STYLE] next."],
    # Issue #109: a paragraph number from a LISTNUM or AUTONUM field joins the same way, and a
    # token at a line start stays on the line with its clause.
    "See Art. [LISTNUM] for details.": ["See Art. [LISTNUM] for details."],
    "Under Para. [AUTONUM] and art. [AUTONUMLGL]. Next.": ["Under Para. [AUTONUM] and art. [AUTONUMLGL].", "Next."],
    "See Sec. [AUTONUMOUT] now. See Art. [LISTNUMS] next.": ["See Sec. [AUTONUMOUT] now.", "See Art.", "[LISTNUMS] next."],
    "[LISTNUM] The tenant pays. Rent is due.": ["[LISTNUM] The tenant pays.", "Rent is due."],
    "Clause [AUTONUM] The term is one year.": ["Clause [AUTONUM] The term is one year."],
    **{text: [text] for text in NUMBERED},
    # Issue #107: only the line's first boundary, and only after a number label; later ones split as before.
    "12. The Customer shall pay. Late fees apply.": ["12. The Customer shall pay.", "Late fees apply."],
    "IV. Results. Discussion follows.": ["IV. Results.", "Discussion follows."],
    "1. 2. Text": ["1. 2.", "Text"],
    "First line.\n3. Second line.": ["First line.", "3. Second line."],
    # Not a label at the start of the line, so these split as before.
    "We had 3. Then more came.": ["We had 3.", "Then more came."],
    "Step 1. Open the file.": ["Step 1.", "Open the file."],
    "2020. It was a good year.": ["2020.", "It was a good year."],
    "1.2020. Too long a group.": ["1.2020.", "Too long a group."],
    "MD. The doctor.": ["MD.", "The doctor."],
    "CD. Track one.": ["CD.", "Track one."],
    "Mix. The paint.": ["Mix.", "The paint."],
    "IIII. Not a numeral.": ["IIII.", "Not a numeral."],
    "IC. Not a numeral.": ["IC.", "Not a numeral."],
    "12.) Closed. Next.": ["12.)", "Closed.", "Next."],
    "12.. Two stops.": ["12..", "Two stops."],
    "10! Exclamation. IV? Question.": ["10!", "Exclamation.", "IV?", "Question."],
    "((1. Two brackets.": ["((1.", "Two brackets."],
    "\uff11\uff12. Full-width digits.": ["\uff11\uff12.", "Full-width digits."],
    # Already one line before #107: a single letter joins as an initial.
    "A. General": ["A. General"],
    "I. Scope": ["I. Scope"],
}

# CORPUS entries whose output issue #54 changes; every other entry is unchanged.
CHANGED_BY_54 = {
    "under_score_word. digits123. 456. Next.",
    ". leading boundary. Next.",
}

CORPUS = [
    "",
    " ",
    "\n",
    "\n\n",
    ".",
    ". ",
    " . ",
    "..",
    "... ",
    "!",
    "? !",
    "One.",
    "One. Two.",
    "One.  Two.\tThree. Four.",
    "  Leading and trailing whitespace.   Second sentence.  ",
    "First line. Still first line.\nSecond line. Its second sentence.",
    "Line one.\n\nLine three after an empty line.\n",
    "Ask e.g. a friend. Or i.e. nobody. Then stop.",
    "See Dr. Smith and Mr. Jones vs. Mrs. Brown. They agree.",
    "Smith et al. found it. Others did not.",
    "See pp. 4-5 and fig. 2. Also Figs. 3 and Eq. 4. Done.",
    "Ref. 12 and refs. 13-14 and vol. 2, no. 3. Next.",
    "St. Ives is near. Sr. and Jr. too. Prof. X agrees. Etc. etc. The end.",
    "J. R. R. Tolkien wrote it. C. S. Lewis read it.",
    "Born in the U.S.A. in 1970. Moved to the U.K. later.",
    "Pi is 3.14 and e is 2.71. Both are irrational.",
    "Version 1.2.3. Version 4.5.6 is next.",
    "Really? Yes! Absolutely... Fine.",
    "Wait!? What?! Okay.",
    "He said “Stop.” Then he left.",
    "She said ‘go.’ He went.",
    "He said \"Stop.\" Then he left.",
    "She said 'go.' He went.",
    "A claim (see below.) Another claim.",
    "A citation.[1] Another.[2] Last.",
    "A claim [see 3.] Another.",
    "Nested.”) Quotes and brackets.”] End.",
    "Café au lait. Naïve résumé. Ünïcödé wörds. Straße.",
    "Ébauche é. Ω. Ж. Next sentence.",
    "日本語の文です。 English after it. Ok.",
    "under_score_word. digits123. 456. Next.",
    "Trailing abbreviation e.g.",
    "Trailing initial A.",
    "a. b. c. d. Done.",
    "A.B.C. Next. X.Y. Next.",
    "Mixed.dots.word. Next.",
    "....leading dots. Next.",
    ". leading boundary. Next.",
    "No terminal punctuation at all",
    "Tabs\tinside\ta sentence. And em spaces. Ok.",
    "Line break after abbreviation e.g.\nNew line starts here. Ok.",
    "MR. SHOUTING. DR. WHO. VS. THEM.",
    "Al. Gore. AL. Gore.",
    "under_score_word. digits123. 456. Next.",
    ". leading boundary. Next.",
    *EXPECTED,
]

FRAGMENTS = [
    "word", "Word", "words", "Another", "x", "A", "b", "J", "R", "Tolkien", "U.S.A", "U.K",
    "e.g", "i.e", "E.g", "Dr", "dr", "Mr", "Mrs", "Ms", "Prof", "St", "vs", "etc", "et al",
    "fig", "Figs", "eq", "Refs", "vol", "no", "pp", "3.14", "1.2.3", "42", "café", "naïve",
    "Ω", "Жук", "日本", "snake_case", "a.b", "...", "", "“", "”", "‘", "’", "\"", "'", "(", ")",
    "[", "]", "[1]", "cf", "Cf", "VIZ", "approx", "ca", "Ch", "chap", "Sec", "secs", "Art",
    "arts", "para", "Paras", "fn", "nos", "Jan", "sept", "Sep", "DEC", "May", "Inc", "Ph.D",
    "5", "2020", "3.2", "élan", "in", "ß", "[SEQ]", "[PAGE]", "[STYLEREF]", "[LISTNUM]",
    "[AUTONUM]", "[AUTONUMLGL]", "[AUTONUMOUT]",
    "12", "4.2.1", "1234", "IV", "xii", "XL", "IIII", "MD", "CV", "Mix", "(1", "[ii", "((2",
]
PUNCTUATION = ["", "", ".", ".", ".", "!", "?", "...", "?!", ".”", ".’", '."', ".'", ".)", ".]",
               "!)", "?”", ".”)", ","]
WHITESPACE = [" ", " ", " ", "  ", "\t", "\n", " ", " \n ", ""]


def random_text(rng: random.Random) -> str:
    pieces = []
    for _ in range(rng.randrange(0, 40)):
        pieces.append(rng.choice(FRAGMENTS))
        pieces.append(rng.choice(PUNCTUATION))
        pieces.append(rng.choice(WHITESPACE))
    if rng.random() < 0.3:
        pieces.insert(0, rng.choice(WHITESPACE))
    return "".join(pieces)


class SentenceTests(unittest.TestCase):
    def test_expected_sentences(self) -> None:
        for text, expected in EXPECTED.items():
            with self.subTest(text=text):
                self.assertEqual(sentences(text), expected)

    def test_joined_cases_were_split_before(self) -> None:
        for text in JOINED:
            with self.subTest(text=text):
                self.assertGreater(len(legacy_sentences(text)), 1)

    def test_numbered_cases_were_split_before(self) -> None:
        for text in NUMBERED:
            with self.subTest(text=text):
                self.assertGreater(len(reference_sentences(text, paragraph_numbers=False)), 1)

    def test_text_without_a_leading_number_label_is_unchanged_by_107(self) -> None:
        # Companions of documents without a typed paragraph number at a line start stay byte-identical.
        rng = random.Random(20261202)
        texts = [*CORPUS, *(random_text(rng) for _ in range(5000))]
        unaffected = [text for text in texts
                      if not any(is_paragraph_number(first) for first in
                                 (normalize(line).split(" ")[0] for line in text.split("\n")))]
        self.assertGreater(len(unaffected), 4000)
        for text in unaffected:
            with self.subTest(text=text):
                self.assertEqual(sentences(text), reference_sentences(text, paragraph_numbers=False))

    def test_corpus_unaffected_by_54_is_unchanged(self) -> None:
        # Companions of documents without the forms issue #54 joins stay byte-identical.
        for text in CORPUS:
            if text in EXPECTED:
                continue
            with self.subTest(text=text):
                if text in CHANGED_BY_54:
                    self.assertNotEqual(sentences(text), legacy_sentences(text))
                else:
                    self.assertEqual(sentences(text), legacy_sentences(text))

    def test_matches_reference_on_corpus(self) -> None:
        for text in CORPUS:
            with self.subTest(text=text):
                self.assertEqual(sentences(text), reference_sentences(text))

    def test_matches_reference_on_seeded_random_text(self) -> None:
        rng = random.Random(20261120)
        for case in range(5000):
            text = random_text(rng)
            with self.subTest(case=case, text=text):
                self.assertEqual(sentences(text), reference_sentences(text))

    def test_matches_reference_on_abbreviation_list(self) -> None:
        for abbreviation in sorted(ABBREVIATIONS):
            for variant in (abbreviation, abbreviation.upper(), abbreviation.capitalize()):
                text = f"Before {variant}. after. Then {variant}.” more! End {variant}."
                with self.subTest(text=text):
                    self.assertEqual(sentences(text), reference_sentences(text))

    def test_number_abbreviations_join_only_before_a_digit(self) -> None:
        for abbreviation in sorted(NUMBER_ABBREVIATIONS):
            for variant in (abbreviation, abbreviation.upper(), abbreviation.capitalize()):
                text = f"See {variant}. 12 here. Then {variant}. Next. Or {variant}. (3) too."
                with self.subTest(text=text):
                    self.assertEqual(sentences(text), [f"See {variant}. 12 here.", f"Then {variant}.",
                                                       "Next.", f"Or {variant}.", "(3) too."])
                    self.assertEqual(sentences(text), reference_sentences(text))

    def test_long_paragraph_splits_in_linear_time(self) -> None:
        # The quadratic algorithm needs well over ten minutes for this line; the
        # linear one needs a fraction of a second. The bound leaves room for slow CI.
        count = 20_000
        text = " ".join(
            f"Sentence {n} cites Dr. Smith et al. and J. R. R. Tolkien, e.g. on pp. {n}-{n + 1}."
            for n in range(count))
        started = time.perf_counter()
        result = sentences(text)
        elapsed = time.perf_counter() - started
        self.assertEqual(len(result), count)
        self.assertEqual(result[0], "Sentence 0 cites Dr. Smith et al. and J. R. R. Tolkien, e.g. on pp. 0-1.")
        self.assertEqual(result[-1], f"Sentence {count - 1} cites Dr. Smith et al. and J. R. R. Tolkien, "
                                     f"e.g. on pp. {count - 1}-{count}.")
        self.assertLess(elapsed, 5.0)


if __name__ == "__main__":
    unittest.main()
