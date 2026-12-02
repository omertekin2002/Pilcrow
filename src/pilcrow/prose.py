"""Deliberately small English-oriented sentence segmentation, not an NLP model."""

import re

ABBREVIATIONS = frozenset(
    "mr mrs ms dr prof sr jr st vs etc e.g i.e fig figs eq eqs ref refs vol no pp al cf viz".split()
)
# Never split after these when the next word starts with a digit ("Art. 5", "Jan. 2020");
# before a capital letter they may end a sentence ("It was Jan. Then it snowed.").
NUMBER_ABBREVIATIONS = frozenset(
    "approx ca ch chap sec secs art arts para paras fn nos "
    "jan feb mar apr jun jul aug sep sept oct nov dec".split()
)
# A caption number from a SEQ field, a chapter number from a STYLEREF field or a paragraph number
# from a LISTNUM or AUTONUM field, shown in place of its digits, so "Ch. [SEQ]", "Ch. [STYLEREF]"
# and "Art. [LISTNUM]" stay one sentence like "Ch. 3".
NUMBER_TOKENS = ("[SEQ]", "[STYLEREF]", "[LISTNUM]", "[AUTONUM]", "[AUTONUMLGL]", "[AUTONUMOUT]")
# Split only after terminal punctuation followed by whitespace. Keep closing quotes
# and reference brackets with the sentence. Decimal points have no following space.
BOUNDARY = re.compile(r'''[.!?]+[”’"')\]]*\s+''')
# One character of the token a full stop ends; a boundary ends in whitespace, so a
# token never reaches back past the previous boundary.
TOKEN_CHAR = re.compile(r"[\w.]")
INITIALISM = re.compile(r"(?:[A-Za-z]\.)*[A-Za-z]")
# A paragraph number typed at the start of a line, with the whitespace after its full stop:
# "12.", "2.3.", "IV." or "xii.", optionally after one "(" or "[". Each Arabic group has
# 1-3 digits, so a year such as "2020." still ends a sentence. A Roman numeral is a valid
# one from I to CCCXCIX, all upper or all lower case; D and M are left out, so words such as
# "MD." or "CD." are not read as numbers. Single letters already join as initials.
PARAGRAPH_NUMBER = re.compile(
    r"[(\[]?(?:(?:[0-9]{1,3}\.)+"
    r"|(?=[IVXLC])C{0,3}(?:XC|XL|L?X{0,3})(?:IX|IV|V?I{0,3})\."
    r"|(?=[ivxlc])c{0,3}(?:xc|xl|l?x{0,3})(?:ix|iv|v?i{0,3})\.)\s+")


def normalize(text: str) -> str:
    return " ".join(text.split())


def abbreviation_candidate(line: str, stop: int) -> str:
    """The run of word characters and dots just before a full stop at ``stop``, or "".

    Scans back only over that run, so splitting a line costs time linear in its length.
    """
    if line[stop] != ".":
        return ""
    first = stop
    while first > 0 and TOKEN_CHAR.match(line, first - 1):
        first -= 1
    return line[first:stop]


def sentences(text: str) -> list[str]:
    """Keep explicit Word line breaks; normalize other whitespace after joining runs."""
    result = []
    for line in text.split("\n"):
        line = normalize(line)
        start = 0
        # A label holds no whitespace, so only the line's first boundary can end one.
        label = PARAGRAPH_NUMBER.match(line)
        for match in BOUNDARY.finditer(line):
            end = match.end()
            # "12. The Customer shall pay." keeps its typed number on the line with its text.
            if label and end == label.end():
                continue
            # A boundary ends in whitespace, so ``end`` is the next word's first character.
            following = line[end:end + 1]
            # A sentence rarely starts lowercase: "Ph.D. in", "Acme Inc. was", "Max. load".
            if following.islower():
                continue
            token = abbreviation_candidate(line, match.start())
            if token:
                lower = token.lower()
                if (lower in ABBREVIATIONS or INITIALISM.fullmatch(token)
                        or (lower in NUMBER_ABBREVIATIONS
                            and (following.isdecimal() or line.startswith(NUMBER_TOKENS, end)))):
                    continue
            result.append(line[start: end].strip())
            start = end
        if line[start:]:
            result.append(line[start:])
    return result
