"""Write src/pilcrow/marks.py: the combining marks of this Python's Unicode database.

Run with the newest Python available (``python3.14 -I scripts/make_mark_table.py``), so the table
covers the newest Unicode version; tests/test_review.py checks it against each Python in CI.
"""

import sys
import unicodedata
from pathlib import Path

CATEGORIES = ("Mn", "Mc", "Me")
PER_LINE = 6


def ranges() -> list[tuple[int, int]]:
    found: list[tuple[int, int]] = []
    for code in range(sys.maxunicode + 1):
        if unicodedata.category(chr(code)) not in CATEGORIES:
            continue
        if found and found[-1][1] == code - 1:
            found[-1] = (found[-1][0], code)
        else:
            found.append((code, code))
    return found


def escape(code: int) -> str:
    return f"\\u{code:04x}" if code <= 0xFFFF else f"\\U{code:08x}"


def render() -> str:
    parts = [escape(lo) if lo == hi else f"{escape(lo)}-{escape(hi)}" for lo, hi in ranges()]
    lines = ['    "' + "".join(parts[n:n + PER_LINE]) + '"' for n in range(0, len(parts), PER_LINE)]
    return (
        '"""Combining marks, as a regular expression character class body (generated, do not edit).\n\n'
        f"Every character in Unicode {unicodedata.unidata_version}'s general categories Mn, Mc and Me,\n"
        "fixed here so word tokens are the same on every supported Python, whatever Unicode\n"
        "version its unicodedata ships. Regenerate with scripts/make_mark_table.py.\n"
        '"""\n\n'
        f'UNICODE_VERSION = "{unicodedata.unidata_version}"\n\n'
        "COMBINING_MARKS = (\n" + "\n".join(lines) + "\n)\n"
    )


if __name__ == "__main__":
    target = Path(__file__).resolve().parent.parent / "src" / "pilcrow" / "marks.py"
    target.write_text(render(), encoding="utf-8")
    print(f"wrote {target} from Unicode {unicodedata.unidata_version}")
