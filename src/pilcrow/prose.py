"""Deliberately small sentence segmentation, not an NLP model.

English-oriented, plus Chinese and Japanese terminators, `…`, French guillemets, and the
full stops of Indic, Arabic, Urdu, Armenian, Ethiopic, Myanmar and Khmer text, ordinal
numbers with a full stop in languages that write them so ("am 3. Oktober"), and Turkish
address and legal abbreviations ("Kısıklı Cad. No: 12", "HMK md. 114") in Turkish text.
"""

import re
import unicodedata
from collections.abc import Iterator
from functools import lru_cache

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
# A superscript citation (AMA, Vancouver, Nature, numeric Zotero and EndNote styles): digits
# (any decimal digits, such as full-width ones), commas, hyphens (also Word's non-breaking
# hyphen), en dashes and the reference symbols * † ‡ § ¶, single spaces between them, with at
# least one digit or symbol ("1,2", "3–5", "†", "１"). Letters ("TM", "st") make it no citation.
CITATION_TEXT = re.compile(r"(?=[^\d*†‡§¶]*[\d*†‡§¶])[\d*†‡§¶,\-–\u2011]+(?: [\d*†‡§¶,\-–\u2011]+)*")
# A marked superscript span, and one held as a citation (see hold_citations).
HELD_SPAN = re.compile("\x03([^\x03\x04]*)\x04")
CITATION = "\x03[^\x03\x04]*\x04"
# What may stand between a terminator and a citation: closers and note references, and
# whitespace before a French closing guillemet ("probants. »¹²").
CLOSER_CHARS = frozenset("”’\"')]»›」』）】〉》")
SPACED_GUILLEMET = re.compile(r"\s[»›]")
STOP_CHARS = frozenset(LATIN_STOPS + "。！？．")
NOTE_TEXTS = ("[^footnote]", "[^endnote]")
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
# Languages that write ordinal numbers with a full stop ("am 3. Oktober", "Yargıtay 17. Hukuk
# Dairesi", "II. Dünya Savaşı"), by primary subtag of the w:lang value of the run holding the
# stop: German, Danish, Norwegian (Bokmål, Nynorsk), Finnish, Icelandic, Faroese, Czech, Slovak,
# Polish, Hungarian, Croatian, Serbian, Bosnian, Slovenian, Estonian, Latvian and Turkish.
ORDINAL_LANGUAGES = frozenset("de da nb nn no fi is fo cs sk pl hu hr sr bs sl et lv tr".split())
# Put by extract.py before each full stop in a run of an ordinal-dot language and consumed by
# sentences(), which never returns it. XML 1.0 text cannot contain it, and it is not whitespace.
ORDINAL_STOP = "\x05"
# Put instead of ORDINAL_STOP before each full stop in a Turkish run (TURKISH_LANGUAGES): the
# ordinal rule reads it as ORDINAL_STOP, and the Turkish abbreviations apply only after it.
TURKISH_STOP = "\x06"
# A full stop marked with ORDINAL_STOP that whitespace follows, the only kind the ordinal rule
# reads, or any full stop marked with TURKISH_STOP: like ABBREVIATIONS, a Turkish abbreviation
# keeps its sentence going before a closer, a note reference or a citation ("Cad.¹ No").
MARKED_STOP = re.compile(ORDINAL_STOP + r"\.(?=\s)|" + TURKISH_STOP + r"\.")
# Turkish, by primary subtag of the run's w:lang value, as for ORDINAL_LANGUAGES.
TURKISH_LANGUAGES = frozenset({"tr"})
# Turkish abbreviations after which, in a Turkish run, a full stop never ends a sentence: address
# words (mahalle, cadde, sokak, bulvar, apartman, site, merkez), titles (avukat, sayın, hazreti,
# doçent, yardımcı) and company and reference words (ticaret, sanayi, limited, bakınız, örneğin).
# Şti., A.Ş. and T.A.Ş. are left out: a company name often ends a sentence with them.
TURKISH_ABBREVIATIONS = frozenset(
    "mah mh cad cd sok sk bulv blv apt sit mrk merk mrkz av sn hz tic san ltd doç yrd bkz örn".split())
# Never split after these in a Turkish run when the next word starts with a digit or is a number
# token, like NUMBER_ABBREVIATIONS ("HMK md. 114"): md. (madde, article) and the legal references
# hd., tk. and bk., which before a capital letter may end a sentence.
TURKISH_NUMBER_ABBREVIATIONS = frozenset("md hd tk bk".split())
# An ordinal before a marked full stop is 1-3 decimal digits (any script's, such as full-width
# ones), optionally in dotted groups ("2.3."; see ordinal_token), or an upper-case Roman numeral
# from I to CCCXCIX, as in PARAGRAPH_NUMBER. A four-digit year ("im Jahr 1990.") still ends a sentence.
ROMAN_ORDINAL = re.compile(r"(?=[IVXLC])C{0,3}(?:XC|XL|L?X{0,3})(?:IX|IV|V?I{0,3})")
# Quotation marks that open a quotation in some language but are not Unicode opening
# punctuation: straight quotes, guillemets (German »…«) and the Finnish and Swedish ”…” and ’…’.
ORDINAL_OPENERS = frozenset("\"'»›”’")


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


def primary_subtag(language: str) -> str:
    """The primary subtag of a w:lang value, in lower case: "tr" for "tr-TR", "TR_tr" or "tr"."""
    return language.replace("_", "-").split("-", 1)[0].lower()


@lru_cache(maxsize=256)
def ordinal_language(language: str) -> bool:
    """Whether a w:lang value ("de-DE", "tr_TR", "NB") names an ordinal-dot language (ORDINAL_LANGUAGES)."""
    return primary_subtag(language) in ORDINAL_LANGUAGES


@lru_cache(maxsize=256)
def turkish_language(language: str) -> bool:
    """Whether a w:lang value ("tr-TR", "tr_TR", "TR") names Turkish (TURKISH_LANGUAGES)."""
    return primary_subtag(language) in TURKISH_LANGUAGES


def turkish_continues(line: str, stop: int, end: int) -> bool:
    """Whether the full stop at ``stop`` of a Turkish run, whose boundary ends at ``end``, ends a
    Turkish abbreviation (TURKISH_ABBREVIATIONS, or TURKISH_NUMBER_ABBREVIATIONS before a digit or
    a number token), so the sentence goes on.

    The abbreviation is a whole token, matched in any case: the Turkish capital "İ" reads as "i",
    and so does "I", which keyboards without Turkish letters type for "İ" ("SIT.", "TIC.").
    """
    token = abbreviation_candidate(line, stop)
    if not token:
        return False
    lower = token.replace("İ", "i").lower()
    return lower in TURKISH_ABBREVIATIONS or (
        lower in TURKISH_NUMBER_ABBREVIATIONS
        and (line[end:end + 1].isdecimal() or line.startswith(NUMBER_TOKENS, end)))


def opens_token(char: str) -> bool:
    """Whether ``char`` may stand just before an ordinal: whitespace, an opening bracket or
    quotation mark (Unicode categories Ps and Pi, such as "(", "（", "„" and "«"), or ORDINAL_OPENERS."""
    return char.isspace() or char in ORDINAL_OPENERS or unicodedata.category(char) in ("Ps", "Pi")


def ordinal_token(line: str, first: int, stop: int) -> bool:
    """Whether ``line[first:stop]`` is an ordinal: a Roman numeral (ROMAN_ORDINAL), or groups of
    1-3 decimal digits joined by full stops, read in one pass with no memory per group."""
    if ROMAN_ORDINAL.fullmatch(line, first, stop):
        return True
    digits = 0
    for index in range(first, stop):
        if line[index] == ".":
            if not digits:
                return False
            digits = 0
        elif line[index].isdecimal() and digits < 3:
            digits += 1
        else:
            return False
    return digits > 0


def ordinal_continues(line: str, start: int, stop: int, end: int) -> bool:
    """Whether the marked full stop at ``stop``, in the sentence that starts at ``start`` and
    whose boundary ends at ``end``, follows an ordinal and only whitespace then a letter follows
    it, so the sentence goes on. The ordinal is a whole token: the sentence's start, whitespace or
    an opening bracket or quotation mark comes before it."""
    if not line[stop + 1:end].isspace() or not line[end:end + 1].isalpha():
        return False
    first = max(start, stop - len(abbreviation_candidate(line, stop)))
    return ordinal_token(line, first, stop) and (first == start or opens_token(line[first - 1]))


def ordinal_stops(line: str) -> Iterator[tuple[int, bool]]:
    """In increasing order, the offsets in ``line`` without its marks of the marked
    full stops MARKED_STOP finds, each with whether TURKISH_STOP marks it (see ordinal_continues
    and turkish_continues).

    Read lazily alongside the boundaries, so a long run of marked full stops costs no memory per stop.
    """
    removed = last = 0
    for match in MARKED_STOP.finditer(line):
        start = match.start()
        removed += line.count(ORDINAL_STOP, last, start) + line.count(TURKISH_STOP, last, start)
        yield start - removed, line[start] == TURKISH_STOP
        removed += 1
        last = match.end()


def plain_text(text: str) -> str:
    """``text`` without the marks around superscript text and before ordinal-language and Turkish full stops."""
    if CITE_START in text:
        text = text.replace(CITE_START, "").replace(CITE_END, "")
    if ORDINAL_STOP in text:
        text = text.replace(ORDINAL_STOP, "")
    return text.replace(TURKISH_STOP, "") if TURKISH_STOP in text else text


def unmarked(line: str) -> str:
    """``line`` without its ORDINAL_STOP and TURKISH_STOP marks."""
    if ORDINAL_STOP in line:
        line = line.replace(ORDINAL_STOP, "")
    return line.replace(TURKISH_STOP, "") if TURKISH_STOP in line else line


def after_stop(text: str, start: int, end: int, after: bool) -> bool:
    """Whether ``text[start:end]`` ends with a terminator followed only by closers and note
    references (a guillemet also by the whitespace before it), or holds only those and
    ``after`` says the same of the text before ``start``.

    Scans back only over that tail, so each character is read once per line.
    """
    index = end
    while index > start:
        if text.endswith(NOTE_TEXTS, start, index):
            index = text.rindex("[^", start, index)
        elif text[index - 1] in CLOSER_CHARS:
            index -= 1
            if text[index] in "»›":
                while index > start and text[index - 1].isspace():
                    index -= 1
        else:
            return text[index - 1] in STOP_CHARS
    return after


def hold_citations(line: str) -> str:
    """``line`` keeping the superscript marks only around citations that follow a terminator,
    with only closers, note references and other citations between and no whitespace, so the
    boundaries can end a sentence after them; every other superscript span loses its marks.

    Neighbouring superscript spans join into one. A citation's whitespace is normalized and the
    whitespace at its end moves out of it, so normalizing the result gives the line's text. A
    full-width full stop between digits stays a decimal point ("３．" then a superscript "50"),
    and after a guillemet with whitespace before it a citation is held only where whitespace or
    the line's end follows it, so a guillemet opening a quotation ("endet. »¹⁴C", "»¹⁴-C")
    still opens it.
    """
    if CITE_START not in line:
        return line
    line = line.replace(CITE_END + CITE_START, "")
    parts = []
    last = 0
    # Whether the text read so far ends after a terminator and only closers, notes and citations,
    # and its last character as it will be split (a span that is no citation loses its marks).
    after, tail = False, ""
    for match in HELD_SPAN.finditer(line):
        begin = match.start()
        gap = line[last:begin]
        after = after_stop(line, last, begin, after)
        before = (tail + gap)[-2:]
        span = match[1]
        core = normalize(span)
        parts.append(gap)
        attached = (SPACED_GUILLEMET.fullmatch(before) is not None and not span[-1].isspace()
                    and match.end() < len(line) and not line[match.end()].isspace())
        if (after and core and not span[0].isspace() and CITATION_TEXT.fullmatch(core) and not attached
                and not (before[-1:] == "．" and before[:1].isdecimal() and core[0].isdecimal())):
            trailing = span[-1].isspace()
            parts.append(CITE_START + core + CITE_END + (" " if trailing else ""))
            after = not trailing
        else:
            parts.append(span)
            after = after_stop(span, 0, len(span), after)
        tail = (tail + gap + parts[-1])[-2:]
        last = match.end()
    parts.append(line[last:])
    return "".join(parts)


def sentences(text: str) -> list[str]:
    """Keep explicit Word line breaks; normalize other whitespace after joining runs.

    Superscript text marked with CITE_START and CITE_END is a citation where it follows a
    terminator (see hold_citations). A full stop marked with ORDINAL_STOP or TURKISH_STOP, from a
    run in an ordinal-dot language, does not end its sentence after an ordinal (see
    ordinal_continues), and one marked with TURKISH_STOP not after a Turkish abbreviation either
    (see turkish_continues). The marks never reach the lines returned.
    """
    result = []
    marked = ORDINAL_STOP in text or TURKISH_STOP in text
    for line in text.split("\n"):
        line = normalize(hold_citations(line))
        # The next marked full stop that whitespace follows, at or after the boundary being read,
        # and whether TURKISH_STOP marks it.
        ordinals: Iterator[tuple[int, bool]] = iter(())
        ordinal, turkish = -1, False
        if marked and (ORDINAL_STOP in line or TURKISH_STOP in line):
            ordinals = ordinal_stops(line)
            ordinal, turkish = next(ordinals, (-1, False))
            line = unmarked(line)
        start = 0
        # A label holds no whitespace, so only the line's first boundary can end one.
        label = PARAGRAPH_NUMBER.match(line)
        for match in BOUNDARY.finditer(line):
            end = match.end()
            # "12. The Customer shall pay." keeps its typed number on the line with its text.
            if label and end == label.end():
                continue
            # Chinese and Japanese terminators never end an abbreviation, so they always split.
            while 0 <= ordinal < match.start():
                ordinal, turkish = next(ordinals, (-1, False))
            if match["latin"] and (latin_continues(line, match.start(), end)
                                   or (ordinal == match.start()
                                       and (ordinal_continues(line, start, ordinal, end)
                                            or (turkish and turkish_continues(line, ordinal, end))))):
                continue
            result.append(line[start: end].strip())
            start = end
        if line[start:]:
            result.append(line[start:])
    return [plain_text(line) for line in result] if CITE_START in text else result
