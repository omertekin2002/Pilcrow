"""Sentence segmentation: matches a naive oracle, in linear time.

Run with ``python -m unittest discover -s tests -v`` from the project root.
"""

from __future__ import annotations

import random
import re
import time
import unicodedata
import unittest
from collections.abc import Callable
from unittest.mock import patch

from pilcrow import prose
from pilcrow.prose import (
    ABBREVIATIONS,
    CITE_END,
    CITE_START,
    FULL_WIDTH_STOP,
    NOTE_MARK,
    NUMBER_ABBREVIATIONS,
    ORDINAL_STOP,
    TURKISH_ABBREVIATIONS,
    TURKISH_NUMBER_ABBREVIATIONS,
    TURKISH_STOP,
    normalize,
    ordinal_language,
    sentences,
    turkish_language,
)

# The abbreviation list before issue #54 added "cf" and "viz".
LEGACY_ABBREVIATIONS = ABBREVIATIONS - {"cf", "viz"}
# The sentence boundary before issue #122: ".", "!" or "?" and closers, then whitespace.
LEGACY_BOUNDARY = re.compile(r'''[.!?]+[”’"')\]]*\s+''')
# Issue #122: the characters whose rules it adds. Text without them splits as before.
NEW_IN_122 = frozenset("。！？．…»›")
# Issue #128: Indic dandas, the Arabic question mark, the Urdu full stop, and the Armenian, Ethiopic,
# Myanmar and Khmer terminators. They end a sentence only where whitespace follows, like ".".
NEW_IN_128 = frozenset("\u0964\u0965\u061f\u06d4\u0589\u1362\u1367\u104b\u17d4")
# Issue #147: the footnote and endnote references extract.py writes. After a full stop, they stay with its sentence.
NOTE_MARKS = ("[^footnote]", "[^endnote]")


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
        for match in LEGACY_BOUNDARY.finditer(line):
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


def is_paragraph_number(prefix: str, *, issue_147: bool = False) -> bool:
    """Whether ``prefix``, a line's text up to a boundary's whitespace, is only a typed paragraph number.

    With ``issue_147``, note references after its full stop belong to it ("1.[^footnote]").
    """
    while issue_147 and prefix.endswith(NOTE_MARKS):
        prefix = prefix[:prefix.rindex("[^")]
    if prefix[:1] in {"(", "["}:
        prefix = prefix[1:]
    if not prefix.endswith("."):
        return False
    groups = prefix[:-1].split(".")
    if all(group and len(group) <= 3 and all(char in "0123456789" for char in group) for group in groups):
        return True
    return prefix[:-1] in ROMAN_LABELS


LATIN_STOPS_122 = ".!?…"
LATIN_STOPS = LATIN_STOPS_122 + "".join(sorted(NEW_IN_128))
LATIN_CLOSERS = "”’\"')]»›"
FULL_WIDTH_CLOSERS = "」』）】〉》”’\"')]»›"


def full_width_stop(line: str, index: int) -> bool:
    """Whether ``line[index]`` ends a Chinese or Japanese sentence; "．" between digits is a decimal point."""
    char = line[index]
    return char in "。！？" or (char == "．" and not (
        index > 0 and line[index - 1].isdecimal() and line[index + 1:index + 2].isdecimal()))


def closing_guillemet(line: str, index: int) -> bool:
    """Whether ``line[index]`` is a "»" or "›" with no word character right after it."""
    after = line[index + 1:index + 2]
    return line[index:index + 1] in {"»", "›"} and not (after.isalnum() or after == "_")


def skip_space(line: str, index: int) -> int:
    while index < len(line) and line[index].isspace():
        index += 1
    return index


# Issue #147: a note reference right after a terminator or closer, the only place its rule applies.
REFERENCE_AFTER_STOP = re.compile(rf"[{re.escape(LATIN_STOPS + LATIN_CLOSERS + FULL_WIDTH_CLOSERS)}。！？．]\[\^")


def note_mark_at(line: str, index: int) -> int:
    """The length of the note reference starting at ``line[index]``, or 0."""
    return next((len(mark) for mark in NOTE_MARKS if line.startswith(mark, index)), 0)


def naive_boundaries(line: str, latin_stops: str = LATIN_STOPS,
                     issue_147: bool = True) -> list[tuple[int, int, bool]]:
    """Issue #122's boundaries as (start, end, latin), found one character at a time.

    A run of terminators with any Chinese or Japanese one in it follows their rule as a whole.
    ``latin_stops`` end a sentence only where whitespace follows; issue #128 added to them.
    With ``issue_147``, note references after a run count as closers; right after a Chinese or
    Japanese run, with no closer among them, they end the sentence even without whitespace.
    """
    def any_stop(index: int) -> bool:
        return line[index] in latin_stops or full_width_stop(line, index)

    found = []
    index = 0
    while index < len(line):
        if not any_stop(index):
            index += 1
            continue
        after = index
        while after < len(line) and any_stop(after):
            after += 1
        if all(line[char] in latin_stops for char in range(index, after)):
            while True:
                if after < len(line) and line[after] in LATIN_CLOSERS:
                    after += 1
                    continue
                if issue_147 and note_mark_at(line, after):
                    after += note_mark_at(line, after)
                    continue
                spaced = skip_space(line, after)
                if spaced > after and closing_guillemet(line, spaced):
                    after = spaced + 1
                    continue
                break
            end = skip_space(line, after)
            if end > after:
                found.append((index, end, True))
        elif after < len(line) and (line[after] in FULL_WIDTH_CLOSERS or (issue_147 and note_mark_at(line, after))):
            closed = False
            while after < len(line):
                if line[after] in FULL_WIDTH_CLOSERS:
                    closed = True
                    after += 1
                elif issue_147 and note_mark_at(line, after):
                    after += note_mark_at(line, after)
                else:
                    break
            end = skip_space(line, after)
            if end > after or not closed:
                found.append((index, end, False))
        else:
            end = skip_space(line, after)
            found.append((index, end, False))
        index = max(end, after)
    return found


def reference_sentences(text: str, *, paragraph_numbers: bool = True, issue_122: bool = True,
                        issue_128: bool = True, issue_147: bool = True) -> list[str]:
    """``legacy_sentences`` plus the rules of issues #54, #107, #122 and #128, written naively as an oracle.

    Each rule is a regex over the whole line before or after the boundary, or a scan one
    character at a time, not the regex ``sentences`` uses, so the two implementations stay
    independent. Without ``paragraph_numbers`` it is the algorithm before issue #107; without
    ``issue_122`` it splits only where ``LEGACY_BOUNDARY`` does, as before issue #122; without
    ``issue_128`` the terminators in ``NEW_IN_128`` do not end a sentence, as before issue #128;
    without ``issue_147`` a note reference after a terminator keeps the sentence going, as before issue #147.
    """
    result = []
    for line in text.split("\n"):
        line = normalize(line)
        start = 0
        boundaries = (naive_boundaries(line, LATIN_STOPS if issue_128 else LATIN_STOPS_122, issue_147) if issue_122
                      else [(match.start(), match.end(), True) for match in LEGACY_BOUNDARY.finditer(line)])
        for begin, end, latin in boundaries:
            prefix = line[:begin + 1]
            suffix = line[end:]
            token = re.search(r"([\w.]+)\.$", prefix)
            # Issue #107: a typed paragraph number at the start of the line keeps its text.
            if paragraph_numbers and is_paragraph_number(line[:end].rstrip(), issue_147=issue_147):
                continue
            # Rule 1: the next word starts lowercase. Issue #122: not after a full-width terminator.
            if latin and re.match(r"\S", suffix) and suffix[0].islower():
                continue
            # Issue #122: only a run of Latin terminators can end an abbreviation.
            if latin and token and (token[1].lower() in LEGACY_ABBREVIATIONS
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

# Issue #122: Chinese and Japanese terminators, "…" and French closing guillemets. Each of these
# was split differently before (see test_changed_by_122_was_split_differently_before).
CHANGED_BY_122 = {
    "中文句子一。中文句子二！中文句子三？": ["中文句子一。", "中文句子二！", "中文句子三？"],
    "日本語の文です。次の文です。": ["日本語の文です。", "次の文です。"],
    "「はい。」 次の文。": ["「はい。」", "次の文。"],
    "中文句子一。中文句子二！中文句子三？日本語の文です。次の文です。": [
        "中文句子一。", "中文句子二！", "中文句子三？", "日本語の文です。", "次の文です。"],
    "本当？！ はい。。。 いいえ。": ["本当？！", "はい。。。", "いいえ。"],
    "全角の句点．次の文．": ["全角の句点．", "次の文．"],
    "ここで終了．2026年に再開します。": ["ここで終了．", "2026年に再開します。"],
    "値は３．次の文。": ["値は３．", "次の文。"],
    "他说：“好。”然后走了。 iPhone は便利です。macOS も。": [
        "他说：“好。”然后走了。", "iPhone は便利です。", "macOS も。"],
    "（注。） 次。": ["（注。）", "次。"],
    "Il a dit « Bonjour. » Puis il est parti.": ["Il a dit « Bonjour. »", "Puis il est parti."],
    "Il a dit «\u00a0Bonjour.\u00a0» Puis\u202fil est parti.": ["Il a dit « Bonjour. »", "Puis il est parti."],
    "« Vraiment ? » Oui ! » Non.": ["« Vraiment ? »", "Oui ! »", "Non."],
    "‹ Oui. › Non.": ["‹ Oui. ›", "Non."],
    "Bonjour.» Puis.": ["Bonjour.»", "Puis."],
    "Ellipsis… Then this.": ["Ellipsis…", "Then this."],
    "He paused…” Then left.": ["He paused…”", "Then left."],
    # A run mixing full-width and Latin terminators follows the full-width rule as a whole.
    "本当？! 次。次！ Next": ["本当？!", "次。", "次！", "Next"],
    "本当？…次。": ["本当？…", "次。"],
    "Wait!？ yes. Hello…。次": ["Wait!？", "yes.", "Hello…。", "次"],
    "See etc.。 Next.": ["See etc.。", "Next."],
}

# Issue #128: Indic, Arabic, Urdu, Armenian, Ethiopic, Myanmar and Khmer terminators end a
# sentence where whitespace follows. Each of these was split differently before (see
# test_changed_by_128_was_split_differently_before).
CHANGED_BY_128 = {
    "यह पहला वाक्य है। यह दूसरा वाक्य है। क्या यह तीसरा है?": [
        "यह पहला वाक्य है।", "यह दूसरा वाक्य है।", "क्या यह तीसरा है?"],
    "He said: যা হবে। Then.": ["He said: যা হবে।", "Then."],
    "هذه الجملة الأولى. هل هذه الثانية؟ نعم هي كذلك.": [
        "هذه الجملة الأولى.", "هل هذه الثانية؟", "نعم هي كذلك."],
    "یہ پہلا جملہ ہے۔ یہ دوسرا جملہ ہے۔": ["یہ پہلا جملہ ہے۔", "یہ دوسرا جملہ ہے۔"],
    "Սա առաջին նախադասությունն է։ Սա երկրորդն է։": ["Սա առաջին նախադասությունն է։", "Սա երկրորդն է։"],
    "ይህ የመጀመሪያው ዓረፍተ ነገር ነው። ይህ ሁለተኛው ነው።": ["ይህ የመጀመሪያው ዓረፍተ ነገር ነው።", "ይህ ሁለተኛው ነው።"],
    "ዝናብ ይዘንባል፧ አዎ።": ["ዝናብ ይዘንባል፧", "አዎ።"],
    "ဒါက ပထမ ဝါကျ ဖြစ်တယ်။ ဒါက ဒုတိယ ဖြစ်တယ်။": ["ဒါက ပထမ ဝါကျ ဖြစ်တယ်။", "ဒါက ဒုတိယ ဖြစ်တယ်။"],
    "ខ្ញុំទៅផ្សារ។ គាត់នៅផ្ទះ។": ["ខ្ញុំទៅផ្សារ។", "គាត់នៅផ្ទះ។"],
    "उसने कहा, “यह सही है।” फिर वह चला गया।": ["उसने कहा, “यह सही है।”", "फिर वह चला गया।"],
    "रामः वनं गच्छति॥ सीता अपि॥": ["रामः वनं गच्छति॥", "सीता अपि॥"],
    # A run of terminators is one boundary, mixed with Latin ones or not.
    "क्या?। अगला।": ["क्या?।", "अगला।"],
    "समाप्त।। अगला।": ["समाप्त।।", "अगला।"],
    "هل هذا صحيح!؟ نعم.": ["هل هذا صحيح!؟", "نعم."],
    "(देखें।) आगे।": ["(देखें।)", "आगे।"],
}

# Issue #147: a footnote or endnote reference after a sentence's full stop stays with that sentence,
# which then ends. Each of these was split differently before (see test_changed_by_147_was_split_differently_before).
CHANGED_BY_147 = {
    "demand.[^endnote] Next one.": ["demand.[^endnote]", "Next one."],
    'He said "stop."[^footnote] Then left.': ['He said "stop."[^footnote]', "Then left."],
    'He said "stop.[^footnote]" Then left.': ['He said "stop.[^footnote]"', "Then left."],
    "A claim.[^footnote][^footnote] Two refs.": ["A claim.[^footnote][^footnote]", "Two refs."],
    "A claim.[^footnote]”[^endnote]) Two refs.": ["A claim.[^footnote]”[^endnote])", "Two refs."],
    "Is it?[^footnote] Yes.": ["Is it?[^footnote]", "Yes."],
    "It ends…[^endnote] Next.": ["It ends…[^endnote]", "Next."],
    "Il a dit « Oui. »[^footnote] Puis rien.": ["Il a dit « Oui. »[^footnote]", "Puis rien."],
    "Il a dit « Oui.[^footnote] » Puis rien.": ["Il a dit « Oui.[^footnote] »", "Puis rien."],
    "यह है।[^footnote] अगला।": ["यह है।[^footnote]", "अगला।"],
    "本当。[^footnote]次に。": ["本当。[^footnote]", "次に。"],
    "本当。[^footnote] 次に。": ["本当。[^footnote]", "次に。"],
    "本当。[^footnote][^endnote]次に。": ["本当。[^footnote][^endnote]", "次に。"],
    "「本当？」[^footnote] 次。": ["「本当？」[^footnote]", "次。"],
    "「本当？[^footnote]」 次。": ["「本当？[^footnote]」", "次。"],
    ("Smith argued that markets clear.[^footnote] Jones disagreed.[^footnote] The debate continued "
     'for a decade.[^footnote] "Nothing was settled."[^footnote] Later work (Lee 2001) reopened '
     "it.[^footnote] We follow Lee."): [
        "Smith argued that markets clear.[^footnote]", "Jones disagreed.[^footnote]",
        "The debate continued for a decade.[^footnote]", '"Nothing was settled."[^footnote]',
        "Later work (Lee 2001) reopened it.[^footnote]", "We follow Lee."],
}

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
    **CHANGED_BY_122,
    **CHANGED_BY_128,
    **CHANGED_BY_147,
    # Issue #147: the rules that keep a sentence going still look at the full stop itself, so these
    # stay one line as they do without the reference: an abbreviation ("no.", "et al."), an initial,
    # a number abbreviation before a digit, a lowercase next word, and a typed paragraph number.
    'He said "no."[^footnote] Then left.': ['He said "no."[^footnote] Then left.'],
    "Smith et al.[^footnote] The rest.": ["Smith et al.[^footnote] The rest."],
    "J.[^footnote] R. Tolkien wrote it.": ["J.[^footnote] R. Tolkien wrote it."],
    "See Art.[^footnote] 5 here.": ["See Art.[^footnote] 5 here."],
    "See Art.[^footnote] [LISTNUM] here.": ["See Art.[^footnote] [LISTNUM] here."],
    "Claim.[^footnote] lowercase goes on.": ["Claim.[^footnote] lowercase goes on."],
    "1.[^footnote] Scope of work. Next.": ["1.[^footnote] Scope of work.", "Next."],
    "IV.[^endnote] Results": ["IV.[^endnote] Results"],
    # Issue #147: unchanged, though they hold a reference. A reference before the stop or mid-sentence,
    # a reference after a closer with no whitespace after it, and no whitespace after a Latin stop.
    "demand[^footnote] and more. Next.": ["demand[^footnote] and more.", "Next."],
    "clear[^footnote]. Next": ["clear[^footnote].", "Next"],
    "「本当？」[^footnote]と言った。": ["「本当？」[^footnote]と言った。"],
    "本当。[^footnote]」と言った。": ["本当。[^footnote]」と言った。"],
    "End.[^footnote]Next.": ["End.[^footnote]Next."],
    "Done.[^footnote]": ["Done.[^footnote]"],
    "本当。 [^footnote]次。": ["本当。", "[^footnote]次。"],
    "[^footnote] Starts a line. Next.": ["[^footnote] Starts a line.", "Next."],
    # Issue #128: unchanged, though they hold its characters. No whitespace after the terminator,
    # or the next word starts lowercase (Armenian has case), so the sentence goes on.
    "है।यह": ["है।यह"],
    "पहला।दूसरा। तीसरा": ["पहला।दूसरा।", "तीसरा"],
    "Սա է։ սա էլ է։": ["Սա է։ սա էլ է։"],
    "यह है। then more.": ["यह है। then more."],
    # The "!" after "؟" already ended the sentence before issue #128.
    "هل هذا صحيح؟! نعم.": ["هل هذا صحيح؟!", "نعم."],
    # Mixed with a Chinese or Japanese terminator, the run follows their rule as a whole.
    "है।。次": ["है।。", "次"],
    # Issue #122: unchanged, though they hold its characters.
    "「こんにちは。」と言った。": ["「こんにちは。」と言った。"],
    "\uff13\uff0e\uff15": ["\uff13\uff0e\uff15"],
    "\uff13\uff0e5 と 3．\uff15。": ["\uff13\uff0e5 と 3．\uff15。"],
    "Absolutely… fine.": ["Absolutely… fine."],
    "fin. « Nouveau": ["fin.", "« Nouveau"],
    'end. "Next': ["end.", '"Next'],
    "Er ging. »Komm!«, rief sie.": ["Er ging.", "»Komm!«, rief sie."],
    "Il dit « Oui. », puis rien.": ["Il dit « Oui. », puis rien."],
    "Il a dit « Bonjour. »": ["Il a dit « Bonjour. »"],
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
# Issue #122: Chinese and Japanese terminators and closers, "…", guillemets and narrow nonbreaking spaces.
FRAGMENTS_122 = [*FRAGMENTS, "中文", "日本語", "「", "」", "『", "』", "（", "）", "【", "〉", "》",
                 "\uff13", "\uff15", "３．５", "«", "»", "›", "‹", "« Oui", "»Komm", "Bonjour", "›x"]
PUNCTUATION_122 = [*PUNCTUATION, "。", "！", "？", "．", "。」", "！』", "？）", "。”", "。\"", "」。",
                   "。。", "？！", "…", "…”", ". »", "! »", "!\u00a0»", "?\u202f›", ".»", "… »", "。 」",
                   ". » »", "。」」", "．\uff15", "？!", "？…", "!？", "…。", ".。」", "?！...", "。.5"]
WHITESPACE_122 = [*WHITESPACE, "\u00a0", "\u202f", "", ""]
# Issue #128: its terminators, alone, in runs, and mixed with Latin and full-width ones.
FRAGMENTS_128 = [*FRAGMENTS_122, "हिंदी", "বাংলা", "عربي", "اردو", "Հայ", "հայ", "አማርኛ", "မြန်မာ", "ខ្មែរ",
                 "डॉ", "१२"]
PUNCTUATION_128 = [*PUNCTUATION_122, "।", "॥", "؟", "۔", "։", "።", "፧", "။", "។", "।।", "?।", "؟!",
                   "؟.", ".।", "।”", "।)", "।。", "。।", "။”", "…።", "। »"]
# Issue #147: footnote and endnote references, alone and after terminators and closers in any order.
FRAGMENTS_147 = [*FRAGMENTS_128, "[^footnote]", "[^endnote]", "x[^footnote]", "[^endnote]y"]
PUNCTUATION_147 = [*PUNCTUATION_128, "[^footnote]", "[^endnote]", ".[^footnote]", ".[^endnote]",
                   ".[^footnote][^endnote]", '."[^footnote]', '.[^footnote]"', ".”[^footnote])",
                   "?[^endnote]", "!”[^footnote]", "…[^footnote]", ". »[^footnote]", ".[^footnote] »",
                   "[^footnote].", "。[^footnote]", "。[^footnote][^endnote]", "。」[^footnote]",
                   "。[^footnote]」", "？）[^endnote]」", "．[^footnote]", "।[^footnote]", "।”[^endnote]",
                   "?。[^footnote]", ".[^footnote]."]


def random_text(rng: random.Random, *, issue_122: bool = False, issue_128: bool = False,
                issue_147: bool = False) -> str:
    fragments, punctuation, whitespace = ((FRAGMENTS_147, PUNCTUATION_147, WHITESPACE_122) if issue_147
                                          else (FRAGMENTS_128, PUNCTUATION_128, WHITESPACE_122) if issue_128
                                          else (FRAGMENTS_122, PUNCTUATION_122, WHITESPACE_122) if issue_122
                                          else (FRAGMENTS, PUNCTUATION, WHITESPACE))
    pieces = []
    for _ in range(rng.randrange(0, 40)):
        pieces.append(rng.choice(fragments))
        pieces.append(rng.choice(punctuation))
        pieces.append(rng.choice(whitespace))
    if rng.random() < 0.3:
        pieces.insert(0, rng.choice(whitespace))
    return "".join(pieces)


# Seeded random texts per differential sweep; a fixed seed keeps every run identical.
SAMPLES = 1000


def sup(text: str) -> str:
    """``text`` marked as superscript, as extract.py hands it to sentences()."""
    return CITE_START + text + CITE_END


# Issue #164: superscript spans, cited and not, alone and after terminators, closers and note references.
# "[^endnote]" is left out, because the oracle below stands it in for a held citation.
FRAGMENTS_164 = [fragment for fragment in FRAGMENTS_147 if "[^endnote]" not in fragment] + [
    sup("TM"), sup("st"), sup("5"), "10" + sup("5"), "x" + sup("2"), sup("[4]")]
PUNCTUATION_164 = [mark for mark in PUNCTUATION_147 if "[^endnote]" not in mark] + [
    "." + sup("1"), "." + sup("1,2"), "." + sup("3–5"), "." + sup("3-5"), "." + sup("1, 4"), "." + sup("*"),
    "." + sup("†‡"), "." + sup("¶ §"), "." + sup("12 "), "." + sup(" 7"), "." + sup("TM"), "." + sup("st"),
    "." + sup("-"), "." + sup(","), "." + sup("1") + sup(",2"), "." + sup("1") + " " + sup("2"),
    '."' + sup("4"), ".”" + sup("4"), ".)" + sup("4"), ".[^footnote]" + sup("4"), "." + sup("4") + "[^footnote]",
    "." + sup("4") + '"', "?" + sup("2"), "!" + sup("2"), "…" + sup("2"), "।" + sup("2"), "。" + sup("1"),
    "。" + sup("1") + "」", "。」" + sup("1"), "？" + sup("2") + sup("3"), "．" + sup("1"), sup("4") + ".",
    sup("4"), " " + sup("4"), ". " + sup("4"), "." + sup("") + "x", "." + sup("4a"), "." + sup("٣"),
    "." + sup("1") + "." + sup("2"), ". »" + sup("1"), "»" + sup("1"), ".»" + sup("1"), " »" + sup("14"),
    "．" + sup("5"), "\uff13．" + sup("50"), "３．" + sup("†"), "5." + sup("5"), "." + sup("1\u20112"),
    "." + sup("1\t2"), ".”" + sup("1") + "[^footnote]" + sup("2"), "x" + sup(".") + sup("1"), sup(".") + "”" + sup("1"),
    ". »" + sup("12"), ".\u00a0»" + sup("3") + " ", ". ›" + sup("4") + "x", "। »" + sup("5"), "。 »" + sup("6"),
    ". » »" + sup("7"), "." + sup("１"), "。" + sup("２３"), "?" + sup("٣"), ". »" + sup("4") + "-", ". »" + sup("4") + "”"]


def random_text_164(rng: random.Random) -> str:
    pieces = []
    for _ in range(rng.randrange(0, 40)):
        pieces.append(rng.choice(FRAGMENTS_164))
        pieces.append(rng.choice(PUNCTUATION_164))
        pieces.append(rng.choice(WHITESPACE_122))
    return "".join(pieces)


CITATION_SEPARATORS = frozenset(",-–\u2011 ")


def follows_stop(prefix: str) -> bool:
    """Whether ``prefix`` ends with a terminator, then only closers and note references, scanned naively."""
    while prefix:
        mark = next((mark for mark in NOTE_MARKS if prefix.endswith(mark)), "")
        if mark:
            prefix = prefix[:-len(mark)]
        elif prefix[-1] in LATIN_CLOSERS + FULL_WIDTH_CLOSERS:
            # A guillemet may have whitespace before it.
            prefix = prefix[:-1].rstrip() if prefix[-1] in "»›" else prefix[:-1]
        else:
            return prefix[-1] in LATIN_STOPS + "。！？．"
    return False


def citation_sentences(text: str) -> list[str]:
    """Issue #164's rule, written naively as an oracle: a superscript span made only of digits,
    commas, hyphens, en dashes, reference symbols and single spaces between them, with a digit or
    symbol, that follows a terminator with only closers and note references (cited ones too)
    between splits like a note reference; after a full-width full stop between digits it does not.

    Each such citation is stood in for by "[^endnote]" (which the text must not hold), split by
    ``reference_sentences``, then put back; every other superscript span is plain text.
    """
    held: list[str] = []
    lines = []
    for line in text.split("\n"):
        line = normalize(line).replace(CITE_END + CITE_START, "")
        out = []
        index = 0
        while index < len(line):
            if line[index] != CITE_START:
                out.append(line[index])
                index += 1
                continue
            close = line.index(CITE_END, index)
            span = line[index + 1:close]
            core = span.rstrip()
            before = "".join(out)
            following = line[close + 1:close + 2]
            if (core and not core[0].isspace() and follows_stop(before)
                    and all(char.isdecimal() or char in "*†‡§¶" or char in CITATION_SEPARATORS for char in core)
                    and "  " not in core and any(char not in CITATION_SEPARATORS for char in core)
                    and not (re.search(r"\d．$", before) and core[0].isdecimal())
                    # After a spaced guillemet, only a citation with whitespace or the line's end after it.
                    and not (re.search(r"\s[»›]$", before) and span == core and following.strip())):
                held.append(core)
                out.append("[^endnote]" + span[len(core):])
            else:
                out.append(span)
            index = close + 1
        lines.append("".join(out))
    result = reference_sentences("\n".join(lines))
    parts = iter(held)
    return [re.sub(r"\[\^endnote\]", lambda _: next(parts), line) for line in result]


# The boundary and typed paragraph number before issue #164, kept verbatim from v0.1.15.
CLOSING_GUILLEMET_164 = r"[»›](?!\w)"
STOPS_164 = ".!?…\u0964\u0965\u061f\u06d4\u0589\u1362\u1367\u104b\u17d4"
ANY_STOP_164 = rf"(?:[{STOPS_164}。！？]|(?!(?<=\d)．\d)．)"
CLOSERS_164 = r'''[」』）】〉》”’"')\]»›]'''
BOUNDARY_BEFORE_164 = re.compile(
    rf'''(?P<latin>(?<![{STOPS_164}。！？．])[{STOPS_164}]+'''
    rf'''(?:[”’"')\]»›]|{NOTE_MARK}|\s+(?={CLOSING_GUILLEMET_164}))*\s+(?!\s|{CLOSING_GUILLEMET_164}))'''
    rf"|(?<![{STOPS_164}。！？．])[{STOPS_164}]*{FULL_WIDTH_STOP}{ANY_STOP_164}*"
    rf"(?:(?:{NOTE_MARK})+(?!{CLOSERS_164}|{NOTE_MARK})\s*"
    rf"|(?:{CLOSERS_164}|{NOTE_MARK})+\s+"
    rf"|(?!{CLOSERS_164}|{ANY_STOP_164}|{NOTE_MARK})\s*)")
PARAGRAPH_NUMBER_BEFORE_164 = re.compile(
    r"[(\[]?(?:(?:[0-9]{1,3}\.)+"
    r"|(?=[IVXLC])C{0,3}(?:XC|XL|L?X{0,3})(?:IX|IV|V?I{0,3})\."
    r"|(?=[ivxlc])c{0,3}(?:xc|xl|l?x{0,3})(?:ix|iv|v?i{0,3})\.)"
    rf"(?:{NOTE_MARK})*\s+")


def sentences_before_164(text: str) -> list[str]:
    with patch.object(prose, "BOUNDARY", BOUNDARY_BEFORE_164), \
            patch.object(prose, "PARAGRAPH_NUMBER", PARAGRAPH_NUMBER_BEFORE_164):
        return sentences(text)


# Issue #164: superscript citations after the full stop, and superscripts that are not citations.
EXPECTED_164 = {
    f"Sentence 0 reports a finding.{sup('1,2')} Sentence 1 reports a finding.{sup('3–5')} Sentence 2.{sup('6')}":
        ["Sentence 0 reports a finding.1,2", "Sentence 1 reports a finding.3–5", "Sentence 2.6"],
    f"本当。{sup('1')}次の文。": ["本当。1", "次の文。"],
    f"本当。{sup('1')} 次の文。": ["本当。1", "次の文。"],
    f"「本当？」{sup('1')}と言った。": ["「本当？」1と言った。"],
    f"「本当？」{sup('1')} 次。": ["「本当？」1", "次。"],
    f"Acme.{sup('TM')} Next.": ["Acme.TM Next."],
    f"The 1{sup('st')} one. Next.": ["The 1st one.", "Next."],
    f"Cited. {sup('4')} Next.": ["Cited.", "4 Next."],
    f"An effect{sup('4')}. Next.": ["An effect4.", "Next."],
    f"Dose 10{sup('5')} units. Next.": ["Dose 105 units.", "Next."],
    f"Smith et al.{sup('5')} reported it. Then more.": ["Smith et al.5 reported it.", "Then more."],
    f"See et al.{sup('5')} Then more.": ["See et al.5 Then more."],
    f"A finding.{sup('5')} and more.": ["A finding.5 and more."],
    f"See Art.{sup('5')} 12 here.": ["See Art.5 12 here."],
    f"1.{sup('2')} Scope of work.": ["1.2 Scope of work."],
    f'He said "stop."{sup("2")} Then left.': ['He said "stop."2', "Then left."],
    f"Clear.{sup('1')}[^footnote] Next.": ["Clear.1[^footnote]", "Next."],
    f"Clear.[^footnote]{sup('1')} Next.": ["Clear.[^footnote]1", "Next."],
    f"A claim.{sup('1')}{sup(', 2')} Next.": ["A claim.1, 2", "Next."],
    f"A claim.{sup('12 ')}Next.": ["A claim.12", "Next."],
    f"A claim.{sup('†')} Next.": ["A claim.†", "Next."],
    f"A claim.{sup('[4]')} Next.": ["A claim.[4] Next."],
    f"A claim.{sup('4a')} Next.": ["A claim.4a Next."],
    f"Line one.{sup('1')}\nLine two.{sup('2')} Three.": ["Line one.1", "Line two.2", "Three."],
    # An opening guillemet or a closer with no terminator before it holds no citation.
    f"Der Bericht endet. »{sup('14')}C wurde gemessen.« Dann.": ["Der Bericht endet.", "»14C wurde gemessen.« Dann."],
    f"See (Smith){sup('4')} Next.": ["See (Smith)4 Next."],
    # A full-width full stop between digits is a decimal point, raised or not.
    f"価格は３．{sup('50')}ドルです。次。": ["価格は３．50ドルです。", "次。"],
    f"本当３．{sup('†')}次。": ["本当３．†", "次。"],
    f"A finding.{sup('1‑3')} Next.": ["A finding.1‑3", "Next."],
    # A French closing guillemet with a space before it keeps the citation after it.
    f"« Les résultats sont probants. »{sup('12')} Une autre étude.": ["« Les résultats sont probants. »12",
                                                                     "Une autre étude."],
    f"« Probants. »{sup('12')} une autre.": ["« Probants. »12 une autre."],
    f"Il dit « oui. »{sup('3')}[^footnote] Puis.": ["Il dit « oui.", "»3[^footnote] Puis."],
    f"Der Bericht endet. »{sup('14')}-C wurde gemessen.«": ["Der Bericht endet.", "»14-C wurde gemessen.«"],
    f"Ok. »{sup('12')}. Puis.": ["Ok.", "»12.", "Puis."],
    f"Fin. »{sup('12')}": ["Fin. »12"],
    # Full-width and other decimal digits are digits.
    f"検証した。{sup('１')}次の試験を行った。": ["検証した。１", "次の試験を行った。"],
    f"A finding.{sup('٣')} Next.": ["A finding.٣", "Next."],
}


class CitationTests(unittest.TestCase):
    """Issue #164: a superscript citation right after a full stop ends its sentence, like a note reference."""

    def test_expected_sentences(self) -> None:
        for text, expected in EXPECTED_164.items():
            with self.subTest(text=text):
                self.assertEqual(sentences(text), expected)
                self.assertEqual(citation_sentences(text), expected)

    def test_matches_the_oracle_on_seeded_random_text(self) -> None:
        rng = random.Random(20261209)
        texts = [random_text_164(rng) for _ in range(5000)]
        self.assertGreater(sum(CITE_START in text for text in texts), 4000)
        for case, text in enumerate(texts):
            with self.subTest(case=case, text=text):
                found = sentences(text)
                self.assertEqual(found, citation_sentences(text))
                self.assertFalse(any(CITE_START in line or CITE_END in line for line in found))

    def test_only_line_breaks_move(self) -> None:
        # The lines hold the text's characters in order, without the marks: only where lines break differs.
        rng = random.Random(20261210)
        for case in range(2000):
            text = random_text_164(rng)
            with self.subTest(case=case, text=text):
                bare = text.replace(CITE_START, "").replace(CITE_END, "")
                self.assertEqual(re.sub(r"\s", "", "".join(sentences(text))), re.sub(r"\s", "", bare))

    def test_text_without_marks_splits_as_before_164(self) -> None:
        # Companions of documents without a superscript span stay byte-identical: their text holds no marks.
        rng = random.Random(20261211)
        texts = [*CORPUS, *(random_text(rng, issue_147=True) for _ in range(5000)),
                 *(random_text_164(rng).replace(CITE_START, "").replace(CITE_END, "") for _ in range(5000))]
        for text in texts:
            with self.subTest(text=text):
                self.assertEqual(sentences(text), sentences_before_164(text))

    def test_long_runs_of_citations_split_in_linear_time(self) -> None:
        count = 20_000
        text = " ".join(f"Sentence {n} reports a finding.{sup(f'{n},{n + 1}')}" for n in range(count))
        runs = ["." + sup("1") * 100_000 + "x", "。" + (sup("1") + "[^footnote]") * 50_000 + "」x",
                ("." + sup("2")) * 100_000 + "x", sup("1 " * 100_000), "." + sup("1 " * 100_000 + "x")]
        started = time.perf_counter()
        result = sentences(text)
        for run in runs:
            self.assertEqual(len(sentences(run)), 1)
        elapsed = time.perf_counter() - started
        self.assertEqual(len(result), count)
        self.assertEqual(result[-1], f"Sentence {count - 1} reports a finding.{count - 1},{count}")
        self.assertLess(elapsed, 5.0)


def ordinal(text: str) -> str:
    """``text`` with every full stop marked, as extract.py hands over a run in an ordinal-dot language."""
    return text.replace(".", ORDINAL_STOP + ".")


# Issue #167: in an ordinal-dot language, a full stop after an ordinal, then whitespace and a
# letter, does not end the sentence.
EXPECTED_167 = {
    "Am 3. Oktober 1990 wurde Deutschland vereint. Danach kam der 2. Weltkrieg nicht.":
        ["Am 3. Oktober 1990 wurde Deutschland vereint.", "Danach kam der 2. Weltkrieg nicht."],
    "Ludwig XIV. war König.": ["Ludwig XIV. war König."],
    "Yargıtay 17. Hukuk Dairesi bu kararı verdi. Sonra II. Dünya Savaşı.":
        ["Yargıtay 17. Hukuk Dairesi bu kararı verdi.", "Sonra II. Dünya Savaşı."],
    "Yönetmeliğin 16. Maddesinin 13. Fıkrası uyarınca karar verildi.":
        ["Yönetmeliğin 16. Maddesinin 13. Fıkrası uyarınca karar verildi."],
    "ATATÜRK CADDESİ 3. SOKAK": ["ATATÜRK CADDESİ 3. SOKAK"],
    "Kapitel 2.3. Absatz 4 gilt.": ["Kapitel 2.3. Absatz 4 gilt."],
    "Im (3. Stock) und „4. Stock“ gilt das.": ["Im (3. Stock) und „4. Stock“ gilt das."],
    "Sonra CCCXCIX. Madde geldi.": ["Sonra CCCXCIX. Madde geldi."],
    # Any script's decimal digits; Finnish and Swedish open a quotation with ” or ’.
    "Am ３. Oktober war es.": ["Am ３. Oktober war es."],
    "Lomakkeessa lukee ”3. SIJA”. Sitten.": ["Lomakkeessa lukee ”3. SIJA”.", "Sitten."],
    "Det står ’2. Plats’ här.": ["Det står ’2. Plats’ här."],
    "Am （３. Oktober） war es kalt.": ["Am （３. Oktober） war es kalt."],
    "Siehe 〔4. Kapitel〕 und ⟨5. Abschnitt⟩ hier.": ["Siehe 〔4. Kapitel〕 und ⟨5. Abschnitt⟩ hier."],
    "Siehe 1.22.333. Absatz hier.": ["Siehe 1.22.333. Absatz hier."],
    "Siehe 1.2222. Absatz hier.": ["Siehe 1.2222.", "Absatz hier."],
    "Siehe 1..2. Absatz hier.": ["Siehe 1..2.", "Absatz hier."],
    "3. Oktober war es.": ["3. Oktober war es."],
    # A sentence's start is a token's start, after a terminator that needs no whitespace; text
    # right after a Latin terminator is no token's start.
    "本当。3. Oktober war es.": ["本当。", "3. Oktober war es."],
    "Wirklich?!…3. Oktober war es.": ["Wirklich?!…3.", "Oktober war es."],
    # Still sentence ends: four digits, a digit, nothing, a closer or note after the stop, another
    # terminator, no whitespace, a lowercase Roman numeral, a number inside a word, a numeral past CCCXCIX.
    "im Jahr 1990. Danach kam es.": ["im Jahr 1990.", "Danach kam es."],
    "Seite 5. 6 Tage später.": ["Seite 5.", "6 Tage später."],
    "Es waren 5.": ["Es waren 5."],
    "Es waren 5. »Gut«, sagte er.": ["Es waren 5.", "»Gut«, sagte er."],
    "Es waren (5.) Dann.": ["Es waren (5.)", "Dann."],
    "Es waren 5.[^footnote] Dann.": ["Es waren 5.[^footnote]", "Dann."],
    "Es waren 5! Dann. Es waren 5? Dann.": ["Es waren 5!", "Dann.", "Es waren 5?", "Dann."],
    "Es waren 5.. Dann.": ["Es waren 5..", "Dann."],
    "Es waren xiv. Dann.": ["Es waren xiv.", "Dann."],
    "Typ A3. Dann.": ["Typ A3.", "Dann."],
    "Es war CD. Dann.": ["Es war CD.", "Dann."],
    "Es waren 5\nDann.": ["Es waren 5", "Dann."],
    "Es waren 5.\nDann.": ["Es waren 5.", "Dann."],
    # Unchanged: a typed paragraph number, abbreviations, lowercase.
    "12. Der Kunde zahlt. Dr. Müller kam.": ["12. Der Kunde zahlt.", "Dr. Müller kam."],
    "Es kam der 3. und dann der 4. Tag.": ["Es kam der 3. und dann der 4. Tag."],
}


# Every Unicode opening bracket and initial quotation mark, and the quotation marks that open in some languages.
OPENERS_167 = "".join(chr(code) for code in range(0x110000)
                      if unicodedata.category(chr(code)) in ("Ps", "Pi")) + "\"'»›”’"


def ordinal_oracle(text: str) -> list[str]:
    """The unmarked lines, with each line ending in an ordinal's full stop joined to the next line of
    the same text line when that starts with a letter, scanned naively."""
    ordinal_end = re.compile(rf"(?:^|(?<=[\s{re.escape(OPENERS_167)}]))(?:(?:\d{{1,3}}\.)*\d{{1,3}}"
                             r"|(?=[IVXLC])C{0,3}(?:XC|XL|L?X{0,3})(?:IX|IV|V?I{0,3}))\.\Z")
    result: list[str] = []
    for line in text.split("\n"):
        joined: list[str] = []
        for found in sentences(line):
            if joined and ordinal_end.search(joined[-1]) and found[:1].isalpha():
                joined[-1] += " " + found
            else:
                joined.append(found)
        result.extend(joined)
    return result


class OrdinalTests(unittest.TestCase):
    """Issue #167: ordinal numbers with a full stop in German, Turkish and other ordinal-dot languages."""

    def test_expected_sentences(self) -> None:
        for text, expected in EXPECTED_167.items():
            with self.subTest(text=text):
                self.assertEqual(sentences(ordinal(text)), expected)
                self.assertEqual(ordinal_oracle(text), expected)

    def test_unmarked_text_splits_as_before(self) -> None:
        self.assertEqual(sentences("Am 3. Oktober. Sonra II. Dünya Savaşı."),
                         ["Am 3.", "Oktober.", "Sonra II.", "Dünya Savaşı."])
        self.assertEqual(sentences("The score was 17. Then we left."), ["The score was 17.", "Then we left."])

    def test_matches_the_oracle_on_seeded_random_text(self) -> None:
        rng = random.Random(20261207)
        texts = [*CORPUS, *(random_text(rng, issue_147=True) for _ in range(5000))]
        for case, text in enumerate(texts):
            with self.subTest(case=case, text=text):
                found = sentences(ordinal(text))
                self.assertEqual(found, ordinal_oracle(text))
                self.assertFalse(any(ORDINAL_STOP in line for line in found))

    def test_marks_with_citations_and_partly_marked_text(self) -> None:
        rng = random.Random(20261208)
        for case in range(2000):
            text = random_text_164(rng)
            with self.subTest(case=case, text=text):
                found = sentences(ordinal(text))
                self.assertFalse(any(ORDINAL_STOP in line for line in found))
                bare = text.replace(CITE_START, "").replace(CITE_END, "")
                self.assertEqual(re.sub(r"\s", "", "".join(found)), re.sub(r"\s", "", bare))
        # Only the marked stop decides: an English run's "17." beside a German run's "3.".
        self.assertEqual(sentences("Am 3" + ORDINAL_STOP + ". Oktober. The score was 17. Then we left."),
                         ["Am 3. Oktober.", "The score was 17.", "Then we left."])

    def test_ordinal_languages(self) -> None:
        for language in ("de", "de-DE", "DE-at", "tr-TR", "tr_TR", "nb-NO", "nn-NO", "no", "da-DK", "fi-FI",
                         "is-IS", "fo-FO", "cs-CZ", "sk-SK", "pl-PL", "hu-HU", "hr-HR", "sr-Latn-RS", "bs-BA",
                         "sl-SI", "et-EE", "lv-LV"):
            with self.subTest(language):
                self.assertTrue(ordinal_language(language))
        for language in ("", "x-none", "en-US", "fr-FR", "ru-RU", "lt-LT", "nl-NL", "deu", "d", "-de"):
            with self.subTest(language):
                self.assertFalse(ordinal_language(language))

    def test_marks_cost_no_memory_per_full_stop(self) -> None:
        # Splitting marked text takes about the memory of the same text with other characters in
        # place of the marks: no offset is kept per marked full stop.
        import tracemalloc

        def peak(text: str) -> int:
            tracemalloc.start()
            try:
                sentences(text)
                return tracemalloc.get_traced_memory()[1]
            finally:
                tracemalloc.stop()

        for shape in (".", ". ", "1. A ", "Am 3. Oktober. "):
            with self.subTest(shape=shape):
                count = 300_000 // len(shape)
                self.assertLess(peak(ordinal(shape) * count), 1.5 * peak(shape.replace(".", "x.") * count) + 2**20)
        # A long dotted number before a marked full stop is read with no memory per group.
        dotted = "Am " + "1." * 150_000 + " Oktober."
        self.assertEqual(sentences(ordinal(dotted)), [dotted])
        self.assertLess(peak(ordinal(dotted)), 1.5 * peak(dotted) + 2**20)

    def test_long_runs_split_in_linear_time(self) -> None:
        count = 20_000
        text = ordinal(" ".join(f"Am {n % 1000}. Oktober kam der {n % 30}. Zug. Satz {n} endet." for n in range(count)))
        runs = [ordinal("1." * 200_000 + " X"), ordinal("1. A " * 200_000), ordinal("I. " * 200_000 + "x")]
        started = time.perf_counter()
        result = sentences(text)
        for run in runs:
            self.assertEqual(len(sentences(run)), 1)
        elapsed = time.perf_counter() - started
        self.assertEqual(len(result), 2 * count)
        self.assertLess(elapsed, 5.0)


def turkish(text: str) -> str:
    """``text`` with every full stop marked, as extract.py hands over a Turkish run."""
    return text.replace(".", TURKISH_STOP + ".")


# Issue #182: in a Turkish run, a full stop after a Turkish address or legal abbreviation does
# not end the sentence; after md., hd., tk. and bk. only before a digit or a number token.
EXPECTED_182 = {
    "Altunizade Mah. Kısıklı Cad. No: 12": ["Altunizade Mah. Kısıklı Cad. No: 12"],
    "SELİMİYE MAH. HAREM İSKELE CAD. HÜLYA APT. NO:3 D:4 ÜSKÜDAR/İSTANBUL":
        ["SELİMİYE MAH. HAREM İSKELE CAD. HÜLYA APT. NO:3 D:4 ÜSKÜDAR/İSTANBUL"],
    "Sayın Av. Osman Yılmaz’ın talebi. Sonra geldi.": ["Sayın Av. Osman Yılmaz’ın talebi.", "Sonra geldi."],
    "HMK md. 114 uyarınca karar verildi.": ["HMK md. 114 uyarınca karar verildi."],
    "HMK Md. [SEQ] uyarınca.": ["HMK Md. [SEQ] uyarınca."],
    "Bu md. Sonra geldi.": ["Bu md.", "Sonra geldi."],
    "Yargıtay 3. HD. 2019/1234 E. sayılı kararı.": ["Yargıtay 3. HD. 2019/1234 E. sayılı kararı."],
    # Every case form, the Turkish dotted capital and the ASCII capital typed for it.
    "Kent SİT. A Blok, Kent Sit. B Blok, Kent sit. C Blok, Kent SIT. D Blok.":
        ["Kent SİT. A Blok, Kent Sit. B Blok, Kent sit. C Blok, Kent SIT. D Blok."],
    "Ana MRK. Bina, Ana Mrk. Bina, Ana MERK. Bina, Ana Mrkz. Bina.":
        ["Ana MRK. Bina, Ana Mrk. Bina, Ana MERK. Bina, Ana Mrkz. Bina."],
    "Acme San. ve TİC. LTD. Şti. Geldi.": ["Acme San. ve TİC. LTD. Şti.", "Geldi."],
    "Atatürk BULV. No 5, Atatürk Blv. No 6, Sk. 7, SK. 8, Cd. 9, CD. 10, Mh. Bir, Sok. İki.":
        ["Atatürk BULV. No 5, Atatürk Blv. No 6, Sk. 7, SK. 8, Cd. 9, CD. 10, Mh. Bir, Sok. İki."],
    "Sn. Ahmet, Hz. Mevlana, Doç. Dr. Ayşe, Yrd. Doç. Ali, bkz. Ek, Örn. Şu.":
        ["Sn. Ahmet, Hz. Mevlana, Doç. Dr. Ayşe, Yrd. Doç. Ali, bkz. Ek, Örn. Şu."],
    # Like the English abbreviations, a closer, note reference or another full stop after the stop
    # keeps the sentence going.
    "Bu (Mah.) Sonra. Bu Cad.[^footnote] Sonra. Bu Mah.. Sonra.": ["Bu (Mah.) Sonra.", "Bu Cad.[^footnote] Sonra.",
                                                                    "Bu Mah.. Sonra."],
    "Bu md.) 5 ve md.” Sonra.": ["Bu md.) 5 ve md.”", "Sonra."],
    # Still sentence ends: left-out abbreviations, ordinary words, a token that is not whole,
    # another terminator first, and the line's end.
    "ABC A.Ş. Geldi. XYZ T.A.Ş. Gitti.": ["ABC A.Ş.", "Geldi.", "XYZ T.A.Ş.", "Gitti."],
    "Bunu kabul eder. Sonra vardır. Gel.": ["Bunu kabul eder.", "Sonra vardır.", "Gel."],
    "Bu Kim. Ali. Bu Hast. Veli.": ["Bu Kim.", "Ali.", "Bu Hast.", "Veli."],
    "Bunu X.Mah. Sonra ekle. Mahal. Sonra.": ["Bunu X.Mah.", "Sonra ekle.", "Mahal.", "Sonra."],
    "Bu Mah! Sonra. Bu Mah!. Sonra.": ["Bu Mah!", "Sonra.", "Bu Mah!.", "Sonra."],
    "Bu Mah.\nSonra.": ["Bu Mah.", "Sonra."],
    # #167's ordinal rule is unchanged under the Turkish mark.
    "Yargıtay 17. Hukuk Dairesi karar verdi. Yıl 1990. Sonra geldi.":
        ["Yargıtay 17. Hukuk Dairesi karar verdi.", "Yıl 1990.", "Sonra geldi."],
}

# The case forms the issue's survey of real documents found, all of which join.
TURKISH_FORMS_182 = ("Mah", "MAH", "Mh", "Cad", "CAD", "Cd", "CD", "Sok", "SOK", "Sk", "SK", "Apt", "APT", "Av",
                     "AV", "MRK", "Merk", "SİT", "TİC", "BULV", "BLV", "Sn", "Hz")
TURKISH_FRAGMENTS_182 = ("Mah", "MAH", "mah", "Cad", "CD", "Sok", "SİT", "Sit", "SIT", "Sıt", "Av", "md", "Md", "HD",
                         "bk", "Şti", "A.Ş", "Ltd", "Doç", "ÖRN", "Mahal", "X.Mah", "eder", "Kısıklı", "İSKELE",
                         "sonra", "17", "1990", "II", "xiv", "114", "[SEQ]", "[LISTNUM]", "No:3")
TURKISH_PUNCTUATION_182 = (".", ". ", ". ", ". ", "! ", "? ", ".) ", ".” ", ".[^footnote] ", "。", "..", " ", " ", "\n",
                           "/", "(", "„")


def random_turkish_text(rng: random.Random) -> str:
    return "".join(rng.choice(TURKISH_FRAGMENTS_182) + rng.choice(TURKISH_PUNCTUATION_182)
                   for _ in range(rng.randrange(0, 30)))


def turkish_oracle(text: str) -> list[str]:
    """``ordinal_oracle`` plus Turkish abbreviations: each line ending in a whole-token Turkish
    abbreviation's full stop (then any terminators, closers and note references) joined to the
    next line of the same text line, always, or for a number abbreviation when that starts with a
    digit or a number token, scanned naively."""
    ordinal_end = re.compile(rf"(?:^|(?<=[\s{re.escape(OPENERS_167)}]))(?:(?:\d{{1,3}}\.)*\d{{1,3}}"
                             r"|(?=[IVXLC])C{0,3}(?:XC|XL|L?X{0,3})(?:IX|IV|V?I{0,3}))\.\Z")
    abbreviation_end = re.compile(r"(?:^|(?<=[^\w.]))([\w.]*?)\.[.!?…”’\"')\]»›]*"
                                  r"(?:\[\^(?:footnote|endnote)\][.!?…”’\"')\]»›]*)*\Z")
    result: list[str] = []
    for line in text.split("\n"):
        joined: list[str] = []
        for found in sentences(line):
            match = abbreviation_end.search(joined[-1]) if joined else None
            key = match[1].replace("İ", "i").lower() if match else ""
            if joined and ((ordinal_end.search(joined[-1]) and found[:1].isalpha())
                           or key in TURKISH_ABBREVIATIONS
                           or (key in TURKISH_NUMBER_ABBREVIATIONS
                               and (found[:1].isdecimal() or found.startswith(("[SEQ]", "[LISTNUM]"))))):
                joined[-1] += " " + found
            else:
                joined.append(found)
        result.extend(joined)
    return result


class TurkishAbbreviationTests(unittest.TestCase):
    """Issue #182: Turkish address and legal abbreviations in Turkish runs."""

    def test_expected_sentences(self) -> None:
        for text, expected in EXPECTED_182.items():
            with self.subTest(text=text):
                self.assertEqual(sentences(turkish(text)), expected)
                self.assertEqual(turkish_oracle(text), expected)

    def test_every_surveyed_form_joins_only_in_a_turkish_run(self) -> None:
        for form in TURKISH_FORMS_182:
            text = f"Bir {form}. Sonra 5. Bina."
            with self.subTest(form=form):
                self.assertEqual(sentences(turkish(text)), [text])
                # Unmarked (English or untagged) and other ordinal-dot languages split as before.
                self.assertEqual(sentences(text), [f"Bir {form}.", "Sonra 5.", "Bina."])
                self.assertEqual(sentences(ordinal(text)), [f"Bir {form}.", "Sonra 5. Bina."])

    def test_ordinal_rule_is_unchanged_under_the_turkish_mark(self) -> None:
        for text, expected in EXPECTED_167.items():
            if any(token.lower() in TURKISH_ABBREVIATIONS for token in re.findall(r"\w+(?=\.)", text)):
                continue  # "Es war CD. Dann." joins in Turkish: "Cd." is a street.
            with self.subTest(text=text):
                self.assertEqual(sentences(turkish(text)), expected)

    def test_matches_the_oracle_on_seeded_random_text(self) -> None:
        rng = random.Random(20261213)
        texts = [*EXPECTED_182, *CORPUS, *(random_turkish_text(rng) for _ in range(5000)),
                 *(random_text(rng, issue_147=True) for _ in range(2000))]
        for case, text in enumerate(texts):
            with self.subTest(case=case, text=text):
                found = sentences(turkish(text))
                self.assertEqual(found, turkish_oracle(text))
                self.assertFalse(any(mark in line for line in found for mark in (ORDINAL_STOP, TURKISH_STOP)))
                # The ordinal mark alone ignores the Turkish abbreviations.
                self.assertEqual(sentences(ordinal(text)), ordinal_oracle(text))

    def test_mixed_marks_and_citations(self) -> None:
        rng = random.Random(20261214)
        for case in range(2000):
            text = random_text_164(rng)
            with self.subTest(case=case, text=text):
                found = sentences(turkish(text))
                self.assertFalse(any(mark in line for line in found for mark in (ORDINAL_STOP, TURKISH_STOP)))
                bare = text.replace(CITE_START, "").replace(CITE_END, "")
                self.assertEqual(re.sub(r"\s", "", "".join(found)), re.sub(r"\s", "", bare))
        # Only a Turkish-marked stop reads Turkish abbreviations: a German run's "Mah." beside a Turkish run's.
        self.assertEqual(sentences("Kent Mah" + ORDINAL_STOP + ". Ali Mah" + TURKISH_STOP + ". Veli Mah. Son."),
                         ["Kent Mah.", "Ali Mah. Veli Mah.", "Son."])

    def test_turkish_languages(self) -> None:
        for language in ("tr", "tr-TR", "TR", "tr_TR", "tr-CY"):
            with self.subTest(language):
                self.assertTrue(turkish_language(language))
                self.assertTrue(ordinal_language(language))
        for language in ("", "x-none", "en-US", "de-DE", "az-Latn-AZ", "tur", "-tr", "t"):
            with self.subTest(language):
                self.assertFalse(turkish_language(language))

    def test_long_runs_split_in_linear_time(self) -> None:
        # Splitting takes about 1.2 s on a laptop; a quadratic path would take hours.
        count = 10_000
        text = turkish(" ".join(f"Kent Mah. Ana Cad. No {n + 1000}. HMK md. {n} uyarınca. Satz {n} endet." for n in range(count)))
        runs = [turkish("Mah. " * 100_000 + "x"), turkish("1. Mah. " * 50_000 + "x")]
        started = time.perf_counter()
        result = sentences(text)
        for run in runs:
            self.assertEqual(len(sentences(run)), 1)
        elapsed = time.perf_counter() - started
        self.assertEqual(len(result), 3 * count)
        self.assertLess(elapsed, 5.0)


class SentenceTests(unittest.TestCase):
    def assert_splits_as(self, texts: list[str], expected: Callable[[str], list[str]]) -> None:
        """``sentences`` agrees with ``expected`` on every text; one assertion, naming the first few that differ."""
        differing = [(text, got, want) for text in texts
                     if (got := sentences(text)) != (want := expected(text))]
        self.assertEqual(differing[:3], [], f"{len(differing)} of {len(texts)} texts split differently")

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
        texts = [*CORPUS, *(random_text(rng) for _ in range(SAMPLES))]
        unaffected = [text for text in texts
                      if not any(is_paragraph_number(first, issue_147=True) for first in
                                 (normalize(line).split(" ")[0] for line in text.split("\n")))]
        self.assertGreater(len(unaffected), SAMPLES * 4 // 5)
        self.assert_splits_as(unaffected, lambda text: reference_sentences(text, paragraph_numbers=False))

    def test_corpus_unaffected_by_54_is_unchanged(self) -> None:
        # Companions of documents without the forms issue #54 joins stay byte-identical.
        for text in CORPUS:
            if text in EXPECTED or NEW_IN_122.intersection(text):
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
        self.assert_splits_as([random_text(rng) for _ in range(SAMPLES)], reference_sentences)

    def test_matches_reference_on_seeded_random_text_with_122_characters(self) -> None:
        rng = random.Random(20261203)
        self.assert_splits_as([random_text(rng, issue_122=True) for _ in range(SAMPLES)], reference_sentences)

    def test_changed_by_122_was_split_differently_before(self) -> None:
        for text, expected in CHANGED_BY_122.items():
            with self.subTest(text=text):
                self.assertNotEqual(reference_sentences(text, issue_122=False), expected)
                self.assertNotEqual(legacy_sentences(text), expected)

    def test_text_without_122_characters_is_unchanged_by_122(self) -> None:
        # Companions of documents without 。！？．…»› stay byte-identical.
        rng = random.Random(20261204)
        # The extended alphabet without its new terminators and closing guillemets still has
        # full-width closers, "«", "‹" and narrow nonbreaking spaces.
        removed = dict.fromkeys(map(ord, NEW_IN_122))
        texts = [*CORPUS, *(random_text(rng) for _ in range(SAMPLES * 2 // 5)),
                 *(random_text(rng, issue_122=True).translate(removed) for _ in range(SAMPLES))]
        unaffected = [text for text in texts if not (NEW_IN_122 | NEW_IN_128).intersection(text)
                      and not REFERENCE_AFTER_STOP.search(text)]
        self.assertGreater(len(unaffected), SAMPLES * 7 // 5)
        self.assert_splits_as(unaffected, lambda text: reference_sentences(text, issue_122=False))

    def test_matches_reference_on_seeded_random_text_with_128_characters(self) -> None:
        rng = random.Random(20261205)
        self.assert_splits_as([random_text(rng, issue_128=True) for _ in range(SAMPLES)], reference_sentences)

    def test_changed_by_128_was_split_differently_before(self) -> None:
        for text, expected in CHANGED_BY_128.items():
            with self.subTest(text=text):
                self.assertNotEqual(reference_sentences(text, issue_128=False), expected)

    def test_text_without_128_characters_is_unchanged_by_128(self) -> None:
        # Companions of documents without the terminators issue #128 adds stay byte-identical.
        rng = random.Random(20261206)
        # The extended alphabet without its new terminators still has Indic, Arabic, Armenian,
        # Ethiopic, Myanmar and Khmer letters and every earlier terminator.
        removed = dict.fromkeys(map(ord, NEW_IN_128))
        texts = [*CORPUS, *(random_text(rng, issue_128=True).translate(removed) for _ in range(SAMPLES))]
        unaffected = [text for text in texts if not NEW_IN_128.intersection(text)]
        self.assertGreater(len(unaffected), SAMPLES)
        self.assert_splits_as(unaffected, lambda text: reference_sentences(text, issue_128=False))

    def test_matches_reference_on_seeded_random_text_with_147_references(self) -> None:
        rng = random.Random(20261207)
        self.assert_splits_as([random_text(rng, issue_147=True) for _ in range(SAMPLES)], reference_sentences)

    def test_changed_by_147_was_split_differently_before(self) -> None:
        for text, expected in CHANGED_BY_147.items():
            with self.subTest(text=text):
                self.assertNotEqual(reference_sentences(text, issue_147=False), expected)

    def test_text_without_a_reference_after_a_stop_is_unchanged_by_147(self) -> None:
        # Companions of documents without a note reference right after a terminator or closer stay byte-identical.
        rng = random.Random(20261208)
        # The extended alphabet, with a space put before each reference that follows a terminator or
        # closer, still has references mid-sentence, after whitespace and before a full stop.
        texts = [*CORPUS, *(random_text(rng, issue_147=True) for _ in range(SAMPLES)),
                 *(REFERENCE_AFTER_STOP.sub(lambda match: match[0][0] + " [^", random_text(rng, issue_147=True))
                   for _ in range(SAMPLES))]
        unaffected = [text for text in texts if not REFERENCE_AFTER_STOP.search(text)]
        self.assertGreater(len(unaffected), SAMPLES)
        self.assertGreater(sum("[^" in text for text in unaffected), SAMPLES * 4 // 5)
        self.assert_splits_as(unaffected, lambda text: reference_sentences(text, issue_147=False))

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
                    # Issue #147: a note reference after the full stop changes none of this.
                    noted = text.replace(". ", ".[^footnote] ")
                    self.assertEqual(sentences(noted), [f"See {variant}.[^footnote] 12 here.[^footnote]",
                                                        f"Then {variant}.[^footnote]", "Next.[^footnote]",
                                                        f"Or {variant}.[^footnote]", "(3) too."])
                    self.assertEqual(sentences(noted), reference_sentences(noted))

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

    def test_long_paragraph_without_spaces_splits_in_linear_time(self) -> None:
        # Issue #122: Chinese and Japanese sentences need no whitespace between them, and
        # a long run of terminators is scanned once, not once per character.
        count = 20_000
        text = "".join(f"这是第{n}句话，引用「好。」结束。" for n in range(count))
        runs = ["。" * 200_000 + "」x", "." * 200_000 + "x", "！" * 200_000 + "）x", "…" * 200_000 + "»x",
                # Issue #128: a long run of dandas, and of mixed Arabic and Latin terminators.
                "।" * 200_000 + "x", "؟." * 100_000 + "x", "।" * 200_000 + "”x",
                # Issue #147: long runs of note references after a terminator, with no split at their end.
                "。" + "[^footnote]" * 50_000 + "」x", "." + "[^endnote]" * 50_000 + "x",
                "。」" + "[^footnote]" * 50_000 + "x", ".[^footnote]" * 50_000 + "x"]
        started = time.perf_counter()
        result = sentences(text)
        for run in runs:
            self.assertEqual(sentences(run), [run])
        elapsed = time.perf_counter() - started
        self.assertEqual(len(result), count)
        self.assertEqual(result[0], "这是第0句话，引用「好。」结束。")
        self.assertEqual(result[-1], f"这是第{count - 1}句话，引用「好。」结束。")
        self.assertLess(elapsed, 5.0)


if __name__ == "__main__":
    unittest.main()
