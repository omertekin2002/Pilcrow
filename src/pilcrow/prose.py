"""Deliberately small sentence segmentation, not an NLP model.

English-oriented, plus Chinese and Japanese terminators, `…`, French guillemets, and the
full stops of Indic, Arabic, Urdu, Armenian, Ethiopic, Myanmar and Khmer text.
"""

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
# A French closing guillemet: one not attached to the word after it, so a German-style
# opening "»Komm" is left alone. It closes the sentence before it even after a space.
CLOSING_GUILLEMET = r"[»›](?!\w)"
# Terminators that end a sentence only where whitespace follows, like ".": the danda "।" and
# double danda "॥" of Devanagari, Bengali and other Indic scripts, the Arabic question mark "؟",
# the Urdu full stop "۔", the Armenian full stop "։", the Ethiopic full stop "።" and question
# mark "፧", the Myanmar section mark "။" and the Khmer khan "។". The Greek question mark (";"
# after NFC) and the Tibetan shad, which also separates phrases, are left out.
LATIN_STOPS = ".!?…\u0964\u0965\u061f\u06d4\u0589\u1362\u1367\u104b\u17d4"
# A full-width terminator; a full-width full stop between digits is a decimal point ("３．５").
FULL_WIDTH_STOP = r"(?:[。！？]|(?!(?<=\d)．\d)．)"
ANY_STOP = rf"(?:[{LATIN_STOPS}。！？]|(?!(?<=\d)．\d)．)"
FULL_WIDTH_CLOSERS = r'''[」』）】〉》”’"')\]»›]'''
# A footnote or endnote reference, as extract.py writes it. Placed after a sentence's full stop
# (``clear.[^footnote] Next``), it belongs to that sentence, like a closing quote.
NOTE_MARK = r"\[\^(?:footnote|endnote)\]"
# Superscript text, as extract.py hands it over: held between these marks until sentences are
# split, then shown as plain text. XML 1.0 text cannot contain either character, and neither is
# whitespace to str.split() or to a regular expression's \s.
CITE_START, CITE_END = "\x03", "\x04"
# A superscript citation (AMA, Vancouver, Nature, numeric Zotero and EndNote styles): digits,
# commas, hyphens, en dashes and the reference symbols * † ‡ § ¶, spaces between them, with at
# least one digit or symbol ("1,2", "3–5", "†"). Letters ("TM", "st") make it no citation.
CITATION_TEXT = re.compile(r"(?=[^0-9*†‡§¶]*[0-9*†‡§¶])[0-9*†‡§¶,\-–]+(?: [0-9*†‡§¶,\-–]+)*")
# A held superscript span, and one held as a citation (see hold_citations).
HELD_SPAN = re.compile("\x03([^\x03\x04]*)\x04")
CITATION = "\x03[^\x03\x04]*\x04"
# A held citation may start only right after a terminator or one of the closers that may
# follow one (a note reference ends in "]").
CITATION_AFTER = frozenset(LATIN_STOPS + "。！？．”’\"')]»›」』）】〉》")
# Split after terminal punctuation (LATIN_STOPS) followed by whitespace. Keep closing quotes,
# reference brackets, closing guillemets and note references, in any order, with the sentence.
# Decimal points have no following space.
# Chinese and Japanese terminators need no whitespace after them, and neither do note references
# right after them ("本当。[^footnote]次"); when closers follow, the sentence ends after the
# closers (and any note references), and only where whitespace follows them. A run that mixes
# the two kinds ("本当？!", "？…") follows the Chinese and Japanese rule as a whole. A boundary
# starts only at the first terminator of a run, so a long run is scanned once, not once per character.
# A held superscript citation counts as a note reference here, so "finding.¹ Next" and
# "本当。¹次" end after it; text with no held citation splits exactly as without this rule.
NOTE = f"(?:{NOTE_MARK}|{CITATION})"
BOUNDARY = re.compile(
    rf'''(?P<latin>(?<![{LATIN_STOPS}。！？．])[{LATIN_STOPS}]+'''
    rf'''(?:[”’"')\]»›]|{NOTE}|\s+(?={CLOSING_GUILLEMET}))*\s+(?!\s|{CLOSING_GUILLEMET}))'''
    rf"|(?<![{LATIN_STOPS}。！？．])[{LATIN_STOPS}]*{FULL_WIDTH_STOP}{ANY_STOP}*"
    rf"(?:{NOTE}+(?!{FULL_WIDTH_CLOSERS}|{NOTE})\s*"
    rf"|(?:{FULL_WIDTH_CLOSERS}|{NOTE})+\s+"
    rf"|(?!{FULL_WIDTH_CLOSERS}|{ANY_STOP}|{NOTE})\s*)")
# One character of the token a full stop ends; a boundary ends in whitespace or a
# full-width terminator, closer or note reference, so a token never reaches back past the
# previous boundary.
TOKEN_CHAR = re.compile(r"[\w.]")
INITIALISM = re.compile(r"(?:[A-Za-z]\.)*[A-Za-z]")
# A paragraph number typed at the start of a line, with the whitespace after its full stop:
# "12.", "2.3.", "IV." or "xii.", optionally after one "(" or "[". Each Arabic group has
# 1-3 digits, so a year such as "2020." still ends a sentence. A Roman numeral is a valid
# one from I to CCCXCIX, all upper or all lower case; D and M are left out, so words such as
# "MD." or "CD." are not read as numbers. Single letters already join as initials. Note
# references and superscript citations after the full stop stay with it ("1.[^footnote] Scope" is
# one line, as "1. Scope" is).
PARAGRAPH_NUMBER = re.compile(
    r"[(\[]?(?:(?:[0-9]{1,3}\.)+"
    r"|(?=[IVXLC])C{0,3}(?:XC|XL|L?X{0,3})(?:IX|IV|V?I{0,3})\."
    r"|(?=[ivxlc])c{0,3}(?:xc|xl|l?x{0,3})(?:ix|iv|v?i{0,3})\.)"
    rf"{NOTE}*\s+")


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


def latin_continues(line: str, stop: int, end: int) -> bool:
    """Whether the sentence goes on past a run of ``LATIN_STOPS`` at ``stop``, whose boundary ends at ``end``.

    A Latin boundary ends in whitespace, so ``end`` is the next word's first character.
    """
    following = line[end:end + 1]
    # A sentence rarely starts lowercase: "Ph.D. in", "Acme Inc. was", "Max. load".
    if following.islower():
        return True
    token = abbreviation_candidate(line, stop)
    if not token:
        return False
    lower = token.lower()
    return bool(lower in ABBREVIATIONS or INITIALISM.fullmatch(token)
                or (lower in NUMBER_ABBREVIATIONS
                    and (following.isdecimal() or line.startswith(NUMBER_TOKENS, end))))


def plain_text(text: str) -> str:
    """``text`` without the marks around superscript text."""
    return text.replace(CITE_START, "").replace(CITE_END, "") if CITE_START in text else text


def hold_citations(line: str) -> str:
    """``line`` keeping the superscript marks only around citations placed right after a
    terminator or its closers, with nothing between, so the boundaries can end a sentence after
    them; every other superscript span loses its marks.

    Neighbouring superscript spans join into one. A citation's whitespace is normalized and the
    whitespace at its end moves out of it, so normalizing the result gives the line's text.
    """
    if CITE_START not in line:
        return line

    def hold(match: re.Match[str]) -> str:
        span = match[1]
        core = normalize(span)
        if (core and not span[0].isspace() and match.start() and line[match.start() - 1] in CITATION_AFTER
                and CITATION_TEXT.fullmatch(core)):
            return CITE_START + core + CITE_END + (" " if span[-1].isspace() else "")
        return span

    line = line.replace(CITE_END + CITE_START, "")
    return HELD_SPAN.sub(hold, line)


def sentences(text: str) -> list[str]:
    """Keep explicit Word line breaks; normalize other whitespace after joining runs.

    Superscript text marked with CITE_START and CITE_END is a citation where it follows a
    terminator (see hold_citations); the marks never reach the lines returned.
    """
    result = []
    for line in text.split("\n"):
        line = normalize(hold_citations(line))
        start = 0
        # A label holds no whitespace, so only the line's first boundary can end one.
        label = PARAGRAPH_NUMBER.match(line)
        for match in BOUNDARY.finditer(line):
            end = match.end()
            # "12. The Customer shall pay." keeps its typed number on the line with its text.
            if label and end == label.end():
                continue
            # Chinese and Japanese terminators never end an abbreviation, so they always split.
            if match["latin"] and latin_continues(line, match.start(), end):
                continue
            result.append(line[start: end].strip())
            start = end
        if line[start:]:
            result.append(line[start:])
    return [plain_text(line) for line in result] if CITE_START in text else result
