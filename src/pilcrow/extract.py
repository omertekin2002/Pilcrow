"""Read WordprocessingML without modifying the package or requiring Word.

This is a prose view, not a Word renderer. All omissions are reported in metadata.
"""

from __future__ import annotations

import contextlib
import hashlib
import io
import json
import posixpath
import re
import struct
import unicodedata
from collections import Counter
from collections.abc import Callable, Iterable, Iterator
from dataclasses import dataclass
from pathlib import Path
from typing import TYPE_CHECKING, Any, BinaryIO, TypeAlias
from zipfile import ZIP_DEFLATED, ZIP_STORED, BadZipFile, ZipFile

from defusedxml import ElementTree as ET

from .prose import (
    CITE_END,
    CITE_START,
    ORDINAL_STOP,
    TURKISH_STOP,
    normalize,
    ordinal_language,
    plain_text,
    sentences,
    turkish_language,
)

if TYPE_CHECKING:
    # Only the node type; all parsing goes through defusedxml.
    from xml.etree.ElementTree import Element

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
# Office Math (OMML) equations.
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
# Word 2010 paragraph IDs and the Word 2012 comments-extended part (reply threads, resolved state).
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
W15 = "http://schemas.microsoft.com/office/word/2012/wordml"
NS = {"w": W}
# Word's bibliography store, a customXml item Word writes into every document; empty unless the
# document cites sources (b:Source entries).
BIBLIOGRAPHY = "http://schemas.openxmlformats.org/officeDocument/2006/bibliography"
# Package parts that hold no document content, so they are neither rendered nor warned about:
# settings, fonts and themes, Word 2010's compatibility copy of the styles, and the co-authoring
# identities of comment authors (whose names each comment already records).
QUIET_PARTS = frozenset({"word/settings.xml", "word/webSettings.xml", "word/fontTable.xml",
                         "word/stylesWithEffects.xml", "word/people.xml"})
QUIET_RELATIONSHIPS = frozenset({"stylesWithEffects", "people"})
# A glossary (building blocks) document's own support parts; the glossary document itself holds
# content and still warns.
GLOSSARY_SUPPORT = frozenset({"settings", "webSettings", "fontTable", "styles", "stylesWithEffects", "theme"})
# Image references: DrawingML blips (r:embed internal, r:link external), the SVG copy
# Word stores in a blip's extension list, and legacy VML image data.
BLIP = "{http://schemas.openxmlformats.org/drawingml/2006/main}blip"
SVG_BLIP = "{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip"
VML = "urn:schemas-microsoft-com:vml"
IMAGEDATA = f"{{{VML}}}imagedata"
O_RELID = "{urn:schemas-microsoft-com:office:office}relid"
# A legacy VML picture: a w:pict holding only shape types (v:shapetype) and shapes (v:shape) that
# each hold one v:imagedata and only presentation markup beside it (see picture_pict).
VML_SHAPE = f"{{{VML}}}shape"
VML_SHAPETYPE = f"{{{VML}}}shapetype"
VML_FILL = f"{{{VML}}}fill"
VML_FORMULAS = f"{{{VML}}}formulas"
VML_FORMULA = f"{{{VML}}}f"
O_LOCK = "{urn:schemas-microsoft-com:office:office}lock"
W10 = "urn:schemas-microsoft-com:office:word"
VML_SHAPETYPE_PARTS = frozenset({f"{{{VML}}}stroke", f"{{{VML}}}path", VML_FORMULAS, O_LOCK})
VML_PICTURE_PARTS = VML_SHAPETYPE_PARTS | {f"{{{VML}}}shadow", f"{{{W10}}}wrap", f"{{{W10}}}anchorlock", VML_FILL}
# What makes a v:fill an image fill (a picture, texture or pattern) rather than a colour.
VML_FILL_IMAGE = frozenset({f"{{{R}}}id", O_RELID, "src"})
# Where an image's alt text lives: the drawing's wp:docPr, else the picture's own pic:cNvPr,
# and a VML shape's alt attribute. A group's wp:docPr describes the group, not its members.
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
DRAWINGS = frozenset({f"{{{WP}}}inline", f"{{{WP}}}anchor"})
PICTURE = f"{{{PIC}}}pic"
GROUPS = frozenset({"{http://schemas.microsoft.com/office/word/2010/wordprocessingGroup}wgp",
                    "{http://schemas.microsoft.com/office/word/2010/wordprocessingGroup}grpSp",
                    f"{{{VML}}}group"})
# Legacy VML WordArt: the text a v:shape draws along its path.
TEXTPATH = f"{{{VML}}}textpath"
# Objects whose content lives in a package part: a DrawingML chart, a SmartArt diagram's
# data part (r:dm; its layout, quick-style and colour parts are formatting), and an OLE
# object. w:altChunk is the fourth, an imported chunk.
CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
CHART = f"{{{CHART_NS}}}chart"
DIAGRAM = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}relIds"
OLE_OBJECT = "{urn:schemas-microsoft-com:office:office}OLEObject"
# An ActiveX form control, as Word writes each field of a web form pasted into a document: a
# w:object (or w:pict) holding the control's VML preview (v:shapetype, a v:shape whose
# v:imagedata is a WMF picture of it) and a w:control whose r:id points at its activeX part
# (an ax:ocx with its class ID, persistence and properties, and an r:id to its state's binary
# part). It shows in prose as a [Form control] line; its state is fingerprinted in objects.
CONTROL = f"{{{W}}}control"
CONTROL_LINE = "[Form control]"
CONTROL_NOTE = ("Form controls (ActiveX) are shown as [Form control] lines; their state is fingerprinted, "
                "not shown, so a changed value makes check stale.")
ACTIVEX = "http://schemas.microsoft.com/office/2006/activeX"
CONTROL_WRAPPERS = frozenset({f"{{{W}}}object", f"{{{W}}}pict"})
# Shape content that a rendered text box still leaves out of the prose.
UNRENDERED_SHAPE_PARTS = frozenset({"pic", "chart", "relIds", "imagedata"})
# A shape that holds no text: a DrawingML shape (wps:wsp, connectors included) with no text box,
# picture fill or ink, or a legacy VML shape holding only presentation markup (VML_SHAPE_PARTS),
# with no text box, picture, image fill or WordArt. It shows in prose as a [Shape: <alt text>] line.
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
WPS_SHAPE = f"{{{WPS}}}wsp"
# What makes a DrawingML shape more than a textless shape: a text box (or a linked box's
# continuation) and a picture fill.
WPS_CONTENT = frozenset({f"{{{WPS}}}txbx", f"{{{WPS}}}linkedTxbx", f"{{{W}}}txbxContent", BLIP, SVG_BLIP})
VML_SHAPES = frozenset(f"{{{VML}}}{name}" for name in
                       ("rect", "roundrect", "oval", "line", "polyline", "arc", "curve", "shape"))
OFFICE = "urn:schemas-microsoft-com:office:office"
VML_SHAPE_PARTS = (frozenset(f"{{{VML}}}{name}" for name in ("fill", "stroke", "shadow", "path", "formulas", "f",
                                                              "handles", "h"))
                   | frozenset(f"{{{OFFICE}}}{name}" for name in ("lock", "extrusion", "callout", "skew", "complex", "fill",
                                                               "left", "top", "right", "bottom", "column"))
                   | frozenset(f"{{{W10}}}{name}" for name in ("wrap", "anchorlock", "bordertop", "borderleft",
                                                                "borderright", "borderbottom")))
# A VML element attribute that points at an image part or file.
VML_REFERENCES = frozenset({f"{{{R}}}id", O_RELID, "src"})
SHAPE_NOTE = ("Shapes without text are shown as [Shape] lines with their alt text; "
              "their kind, size, position and formatting are not compared.")
TEXT_BOX_NOTE = ("Text box text is shown in [Text box] blocks after its anchoring paragraph; "
                 "position, anchoring, wrapping and shape formatting are not compared.")
# A SmartArt diagram's data model (the r:dm part): its points, and the parOf connections
# that make its outline. Only node and assistant points hold prose.
DGM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
# DrawingML graphics recorded and noted on their own (images, charts and SmartArt diagrams):
# the drawing markup around them is not audited.
GRAPHIC_DATA = f"{{{A}}}graphicData"
RECOGNISED_GRAPHICS = frozenset({PICTURE, CHART, DIAGRAM})
DIAGRAM_NOTE = ("SmartArt diagram text is shown as an outline in [Diagram] blocks after its anchoring paragraph; "
                "layout, shapes and formatting are not shown, and the diagram's data part is fingerprinted in objects.")
DIAGRAM_UNREACHED_NOTE = ("Some SmartArt diagram text is not connected to the diagram's outline; "
                          "it is shown at the top level after the outline.")
# Outline levels deeper than this are indented as this level, as list items are.
MAX_DIAGRAM_INDENT = 20
# A chart part's labels (c:chartSpace/c:chart): its title, axis titles, series names and string
# categories, from rich text or the cached values Word displays. Data values are not prose.
CHART_NOTE = ("Chart titles, axis titles, series names and text categories are shown in [Chart] blocks after "
              "their anchoring paragraph, from the chart's cached values; data values, numeric categories, "
              "data labels and formatting are not shown, and the chart part is fingerprinted in objects.")
CHART_AXES = frozenset(f"{{{CHART_NS}}}{name}" for name in ("catAx", "valAx", "dateAx", "serAx"))
# Category lines shown per chart; the rest are counted in one "(N more)" line.
MAX_CHART_CATEGORIES = 200
# A table row that starts or ends part-way across the table (w:gridBefore, w:gridAfter in its
# w:trPr) shows an (empty) cell per skipped grid column, as a LibreOffice save writes one. Each
# count is capped at the table's w:tblGrid column count, or at Word's 63-column limit without a
# grid, and a document shows at most MAX_SKIPPED_GRID_CELLS such cells, so hostile values cannot
# blow up prose.
MAX_SKIPPED_GRID_COLUMNS = 63
MAX_SKIPPED_GRID_CELLS = 100_000
SKIPPED_GRID_WARNING = ("Some table rows skip more grid columns (w:gridBefore, w:gridAfter) than prose shows "
                        "as (empty) cells; inspect the DOCX.")
LIST_NOTE = ("List boundaries and indentation are retained; bullet and number formats are recorded in "
             "metadata, but counter values and bullet glyphs are not reconstructed.")
UNKNOWN_LIST_NOTE = ("Some list numbering formats could not be resolved (no numbering part, an unknown "
                     "list or level, or style-linked numbering); they are recorded as unknown.")
IMAGE_NOTE = "Images are compared by content hash only; size, position, cropping, and alt text are not compared."
# Replaces IMAGE_NOTE only when an image has alt text, so other documents keep their companions.
IMAGE_ALT_NOTE = "Images are compared by content hash and alt text; size, position, and cropping are not compared."
MISSING_IMAGE_NOTE = ("Some image relationships are missing or point to missing parts; "
                      "those images are recorded without a hash.")
MISSING_OBJECT_NOTE = ("Some chart, diagram, embedded object or imported chunk relationships are missing "
                       "or point to missing parts; those objects are recorded without a hash.")
COMMENT_NOTE = ("Comment text, authors, anchored text, replies, and resolved state are recorded; "
                "dates and rich formatting are not compared.")
UNANCHORED_COMMENT_NOTE = ("Some comments are not anchored in any rendered part; "
                           "their anchor is recorded as null.")
MISSING_NOTE_NOTE = "Some footnote or endnote references have no matching note."
UNREFERENCED_NOTE_NOTE = ("Some footnotes or endnotes are not referenced where the document shows them; "
                          "they are listed under Unreferenced notes at the end of prose.")
UNCLOSED_COMMENT_NOTE = ("Some comment ranges are missing a start or an end; their anchors run "
                         "from the start or to the end of the story part.")
HEADER_FOOTER_NOTE = ("Headers and footers are shown in [Header] and [Footer] blocks before and after the section "
                      "that uses them, each part once, without part names; first-page and even-page ones Word "
                      "does not show (no Different First Page or Different Odd & Even Pages) and unreferenced "
                      "ones are left out and not compared.")
FORM_FIELD_NOTE = ("Legacy form field checkbox and dropdown state is shown in prose and recorded in field "
                   "metadata; form field names and text form field settings are not compared.")
# Fields whose saved result Word and LibreOffice recompute without an edit (dates and times on
# open, print or save; page numbers and counts whenever pagination moves). Prose shows a
# [COMMAND] token in place of their result, so a save without edits changes nothing.
VOLATILE_FIELDS = frozenset("DATE TIME SAVEDATE PRINTDATE EDITTIME REVNUM PAGE NUMPAGES SECTIONPAGES "
                            "SECTION PAGEREF NUMWORDS NUMCHARS FILESIZE".split())
VOLATILE_FIELD_NOTE = ("Page numbers, dates, times and document statistics from fields are shown as [PAGE], "
                       "[DATE], …, because Word and LibreOffice recompute them on open, print or save; "
                       "their values are not compared.")
# Caption numbers: Word renumbers every later SEQ field as soon as a caption is inserted, so
# prose shows [SEQ] in place of their result, unless the field is locked or resets its number
# with \r (Word does not renumber those). SEQ with \h shows nothing, as in Word, unless a \*
# format switch overrides it.
SEQ_FIELD_NOTE = ("Caption numbers from SEQ fields are shown as [SEQ], because Word renumbers them when a "
                  "caption is inserted; their values are not compared.")
# Chapter numbers: a STYLEREF with a paragraph-number switch (\n, \r, \w or \s) shows the nearest
# heading's list number, which Word renumbers as soon as a heading is inserted, so prose shows
# [STYLEREF] in place of its result, unless the field is locked. A STYLEREF without one shows
# the heading's text and keeps its saved result.
STYLEREF_NUMBER_SWITCHES = frozenset({"\\n", "\\r", "\\w", "\\s"})
STYLEREF_FIELD_NOTE = ("Chapter numbers from STYLEREF fields are shown as [STYLEREF], because Word renumbers "
                       "them when a heading is inserted; their values are not compared.")
# Automatic paragraph numbers: Word renumbers every later LISTNUM and AUTONUM field as soon as a
# paragraph holding one is inserted, so prose shows [LISTNUM], [AUTONUM], [AUTONUMLGL] or
# [AUTONUMOUT] in place of their result, unless the field is locked or (LISTNUM only) fixes its
# number with a \s start-at switch. AUTONUM's switches (\s separator, \e) never fix the number.
AUTONUM_FIELDS = frozenset({"AUTONUM", "AUTONUMLGL", "AUTONUMOUT"})
LISTNUM_FIELD_NOTE = ("Automatic paragraph numbers from LISTNUM and AUTONUM fields are shown as [LISTNUM], "
                      "[AUTONUM], …, because Word renumbers them when a paragraph is inserted; their values "
                      "are not compared.")
FIELD_TOKEN_NOTES = {"[SEQ]": SEQ_FIELD_NOTE, "[STYLEREF]": STYLEREF_FIELD_NOTE, "[LISTNUM]": LISTNUM_FIELD_NOTE,
                     **{f"[{command}]": LISTNUM_FIELD_NOTE for command in AUTONUM_FIELDS}}
# A field instruction's words: a quoted argument (with \" and \\ escapes) or a run of non-spaces.
FIELD_WORD = re.compile(r'"(?:[^"\\]|\\.)*"?|[^\s"]+')
# The general format switches that only keep a field result's manual formatting when Word
# updates it, never changing its text: left out of field fingerprints.
MERGEFORMAT_SWITCHES = frozenset({"mergeformat", "mergeformatinet"})
# HYPERLINK field switches that take an argument: \l anchor, \o tooltip, \t target frame, and
# the general \* format switch (with \@ and \# for completeness).
HYPERLINK_ARGUMENT_SWITCHES = frozenset({"\\l", "\\o", "\\t", "\\*", "\\@", "\\#"})
# A legacy checkbox form field's state in prose: the glyphs Word's content-control checkboxes use.
CHECKED, UNCHECKED = "\u2612", "\u2610"
# The merge prefixes a flat table row puts before a merged cell's text (see row_line).
MERGE_PREFIXES = ("[span=", "[vertical-merge=")
MIB = 1024 * 1024
# Package safety limits. Parsed parts (XML and .rels) are read whole into memory, so they
# have tight caps; media is hashed in fixed-size chunks, so only the package-wide total
# applies to it, which bounds decompression time. Word's own documented ceiling for a
# document with graphics is 512 MB.
MAX_ENTRIES = 4096
MAX_PACKAGE_BYTES = 1024 * MIB
MAX_PARSED_PART_BYTES = 16 * MIB
MAX_PARSED_TOTAL_BYTES = 64 * MIB
HASH_CHUNK_BYTES = 1 * MIB
# The only ZIP methods OPC allows, and the only ones zipfile decompresses with bounded
# output: it inflates a whole BZIP2, LZMA or Zstandard chunk at once, so a small
# compressed part could expand to gigabytes in memory before any limit applies.
BOUNDED_COMPRESSION = frozenset({ZIP_STORED, ZIP_DEFLATED})
# Inputs that are not ZIP packages, named in read errors instead of advising to finish saving.
OLE_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"  # an OLE compound file: legacy Office, or encrypted OOXML
LFS_POINTER = b"version https://git-lfs.github.com/spec/"
# Sectors read to list an OLE compound file's directory (directory, FAT and DIFAT sectors
# together): at most 256 KiB, however large or hostile the file.
MAX_OLE_SECTORS = 64
OLE_END = 0xFFFFFFFA  # sector numbers from here up mark the end of a chain or a free sector
# Relationship Id -> (type suffix, target, is external).
Relationships: TypeAlias = dict[str | None, tuple[str, str, bool]]


def w(name: str) -> str:
    return f"{{{W}}}{name}"


COMMENT_MARKERS = frozenset({w("commentRangeStart"), w("commentRangeEnd"), w("commentReference")})
# Tracked changes to a paragraph mark, in its run properties (w:pPr/w:rPr): a deleted mark
# joins the paragraph to the next one, an inserted mark starts a new paragraph.
DELETED_MARKS = frozenset({w("del"), w("moveFrom")})
INSERTED_MARKS = frozenset({w("ins"), w("moveTo")})
# Drop cap frames (w:framePr/@w:dropCap) Word draws as the first letter of the next paragraph.
DROP_CAPS = frozenset({"drop", "margin"})
# Block-level markers with no text, which a paragraph joins over to the next paragraph.
JOIN_TRANSPARENT = COMMENT_MARKERS | frozenset(map(w, (
    "bookmarkStart bookmarkEnd permStart permEnd proofErr "
    "moveFromRangeStart moveFromRangeEnd moveToRangeStart moveToRangeEnd").split()))
# Marks rendered as one space: tabs (w:ptab is the positional tab of Word's header and footer
# layouts) and line breaks.
NOTE_REFERENCES = frozenset({w("footnoteReference"), w("endnoteReference")})
# Notes Word draws as separators between the text and the notes, not as notes.
NOTE_SEPARATORS = frozenset({"separator", "continuationSeparator", "continuationNotice"})
# Stands in for a note's block until every note is read. XML text cannot hold U+0000,
# so no document text can look like one.
NOTE_PLACEHOLDER = re.compile("\x00([0-9]+)\x00")
# Stands in for the header and footer blocks at a section boundary until they are read.
SECTION_PLACEHOLDER = re.compile("\x00s([0-9]+)\x00")
# A placeholder with the block separator before it, if any.
SECTION_BOUNDARY = re.compile("(\n\n)?\x00s([0-9]+)\x00")
# Header and footer reference types in the order a section's blocks show them.
HEADER_FOOTER_TYPES = ("default", "first", "even")
# Body-level containers whose paragraphs are still body paragraphs, so their section breaks count.
SECTION_CONTAINERS = frozenset(map(w, ("sdt", "sdtContent", "customXml", "ins", "moveTo")))
SPACES = frozenset({w("tab"), w("ptab"), w("br"), w("cr")})
# Run properties that change what text means on the page, recorded in metadata["formatting"]
# by the name the review uses: single and double strike, and w:vertAlign's raised and lowered values.
STRIKES = ("dstrike", "strike")
VERTICAL = {"superscript": "superscript", "subscript": "subscript"}
# The kinds of a fragment whose formatting is not recorded (a field result, note reference,
# equation, picture line or placeholder). Its text is left out of spans and their context, so a
# span runs on across it, as across proofing marks and bookmarks, and a changed field result
# or picture is reported once, in its own section.
UNFORMATTED = ""
# Visible text before a formatted span that its entry keeps as context, in characters.
FORMATTING_CONTEXT = 30
# Legacy form field data (w:ffData) by element: the children whose meaning is recorded, or that
# only set behaviour (the field's name, macros, help text, enabled state). Anything else, such as w:textInput and
# its children, keeps the unsupported construct warning.
FORM_DATA = {
    w("ffData"): frozenset(map(w, ("name", "enabled", "calcOnExit", "entryMacro", "exitMacro", "helpText",
                                   "statusText", "checkBox", "ddList"))),
    w("checkBox"): frozenset(map(w, ("size", "sizeAuto", "default", "checked"))),
    w("ddList"): frozenset(map(w, ("result", "default", "listEntry"))),
}
EQUATIONS = frozenset({f"{{{M}}}oMathPara", f"{{{M}}}oMath"})
# Markup an equation's fingerprint leaves out: deleted content, formatting, and markers whose
# IDs Word renumbers on save. Proofing, bookmark, permission and move range markers carry no
# content; comment markers are anchors, not equation content.
EQUATION_DROPPED = frozenset({
    w("del"), w("moveFrom"), w("rPr"), f"{{{M}}}ctrlPr", w("proofErr"), w("bookmarkStart"), w("bookmarkEnd"),
    w("permStart"), w("permEnd"), w("moveFromRangeStart"), w("moveFromRangeEnd"), w("moveToRangeStart"),
    w("moveToRangeEnd"), *COMMENT_MARKERS,
})
EQUATION_UNWRAPPED = frozenset({w("ins"), w("moveTo")})
# Attributes that change on every save without changing the equation.
EQUATION_IGNORED_ATTRIBUTES = frozenset({f"{{{W14}}}paraId", f"{{{W14}}}textId"})


def om(name: str) -> str:
    return f"{{{M}}}{name}"


MATH_NOTE = ("Equations are shown as linear [Math: …] text; layout, fonts and alignment are not compared, "
             "and equation fingerprints are in objects.")
SYMBOL_WARNING = "Unsupported sym: content is not rendered in prose; inspect the DOCX in Word."
SYMBOL_NOTE = "Symbol-font characters (w:sym) are shown as their Unicode equivalents; the font is recorded in metadata."
# The Symbol font's characters by code, from the standard Adobe Symbol encoding. Codes whose only
# Unicode equivalent is in the Private Use Area (the radical, arrow and integral extenders and
# the bracket and brace pieces) are left out, and so are the unassigned ones: they keep the
# [Unsupported sym] placeholder. The serif and sans serif ®, © and ™ are the same characters.
SYMBOL_FONT: dict[int, str] = {
    **dict(zip(range(0x20, 0x60), " !∀#∃%&∋()∗+,−./0123456789:;<=>?≅ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ[∴]⊥_", strict=True)),
    **dict(zip(range(0x61, 0x7F), "αβχδεφγηιϕκλμνοπθρστυϖωξψζ{|}∼", strict=True)),
    **dict(zip(range(0xA0, 0xBD), "€ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓°±″≥×∝∂•÷≠≡≈…", strict=True)),
    **dict(zip(range(0xBF, 0xE6), "↵ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉∠∇®©™∏√⋅¬∧∨⇔⇐⇑⇒⇓◊⟨®©™∑", strict=True)),
    0xF1: "⟩", 0xF2: "∫", 0xF3: "⌠", 0xF5: "⌡",
}
SYMBOL_CODE = re.compile("[0-9A-Fa-f]{1,4}")
# Fonts whose characters are glyphs, not the letters their codes name, when the document's font
# table does not say (w:charset 02, the symbol character set, says so). A w:sym in any other
# font is text pasted one character at a time, read as that character (see Reader.font_text).
SYMBOL_FONTS = frozenset(name.casefold() for name in (
    "Symbol", "Wingdings", "Wingdings 2", "Wingdings 3", "Webdings", "Marlett", "MT Extra",
    "ZapfDingbats", "Zapf Dingbats"))
SYMBOL_CHARSET = "02"
# An equation's text, or a picture line, is held between these marks inside a paragraph until its
# sentences are split, so neither is ever broken across lines.
# XML 1.0 text cannot contain either character, so document text never holds them.
MATH_START, MATH_END = "\x01", "\x02"
MATH_SPAN = re.compile("\x01([^\x02]*)\x02")
MATH_HELD = re.compile("\x01([0-9]+)\x02")
# Math elements whose linear text is their content's text, one after another.
MATH_CONTAINERS = frozenset(map(om, "oMathPara oMath e num den sub sup deg lim fName mr r".split()))
# Math structures with a linear form of their own (m:m, a matrix, is read row by row).
MATH_STRUCTURES = frozenset(map(om, "f sSup sSub sSubSup sPre rad d nary func limLow limUpp acc bar groupChr "
                                    "box borderBox phant eqArr".split()))
# A single atom needs no parentheses as an argument: only letters, a number, or one character.
MATH_ATOM = re.compile(r"[^\W\d_]+|[0-9]+(?:\.[0-9]+)?|.", re.DOTALL)


def field_command(instruction: str) -> str:
    """A field instruction's command: its first word, normalized, as recorded in metadata."""
    return normalize(instruction).split(" ", 1)[0]


def volatile_token(instruction: str, locked: bool = False) -> str | None:
    """The prose token shown in place of a volatile field's result, such as [PAGE], else None.

    A SEQ field gives [SEQ], or "" (nothing shown, as in Word) with an unquoted \\h switch and no
    \\* format switch, which would override it;
    otherwise a locked SEQ field or one with a \\r reset keeps its saved result (None), because
    Word does not renumber it. An unlocked STYLEREF field with an unquoted paragraph-number switch
    (\\n, \\r, \\w or \\s) gives [STYLEREF]; one without (the heading's text) keeps its result.
    An unlocked LISTNUM field gives [LISTNUM] unless an unquoted \\s start-at switch fixes its
    number, and an unlocked AUTONUM, AUTONUMLGL or AUTONUMOUT field always gives its token.
    """
    command = field_command(instruction).upper()
    if command in AUTONUM_FIELDS:
        return None if locked else f"[{command}]"
    switches = ({word.casefold() for word in FIELD_WORD.findall(instruction)[1:] if word.startswith("\\")}
                if command in {"SEQ", "STYLEREF", "LISTNUM"} else set())
    if command == "LISTNUM":
        return None if locked or any(re.fullmatch(r"\\s[0-9]*", switch) for switch in switches) else "[LISTNUM]"
    if command == "STYLEREF":
        return None if locked or not switches & STYLEREF_NUMBER_SWITCHES else "[STYLEREF]"
    if command == "SEQ":
        # \h hides the result unless a general format switch (\*) overrides it.
        if "\\h" in switches and not any(switch.startswith("\\*") for switch in switches):
            return ""
        return None if locked or any(re.fullmatch(r"\\r[0-9]*", switch) for switch in switches) else "[SEQ]"
    return f"[{command}]" if command in VOLATILE_FIELDS else None


def field_fingerprint(instruction: str) -> str:
    """A normalized field instruction as its fingerprint counts it: without any unquoted
    \\* MERGEFORMAT or \\* MERGEFORMATINET switch (any case, with or without a space after
    \\*), which never changes the result's text. Other instructions are returned unchanged."""
    words = list(FIELD_WORD.finditer(instruction))
    spans: list[tuple[int, int]] = []
    index = 0
    while index < len(words):
        word = words[index][0]
        if word.startswith("\\*") and word[2:].casefold() in MERGEFORMAT_SWITCHES:
            spans.append((words[index].start(), words[index].end()))
        elif (word == "\\*" and index + 1 < len(words)
              and words[index + 1][0].casefold() in MERGEFORMAT_SWITCHES):
            index += 1
            spans.append((words[index - 1].start(), words[index].end()))
        index += 1
    if not spans:
        return instruction
    kept: list[str] = []
    start = 0
    for begin, end in spans:
        kept.append(instruction[start:begin])
        start = end
    kept.append(instruction[start:])
    return normalize(" ".join(kept))


def field_argument(word: str) -> str:
    """A field instruction word as an argument: a quoted one without its quotes, with \\" and
    \\\\ unescaped; an unquoted one as written."""
    quoted = re.fullmatch(r'"((?:[^"\\]|\\.)*)"?', word)
    return word if quoted is None else re.sub(r'\\(["\\])', r"\1", quoted[1])


def hyperlink_target(instruction: str) -> str | None:
    """A HYPERLINK field's destination, recorded like a w:hyperlink's, else None for other fields.

    The first argument that is not a switch is the URL or path; a \\l "anchor" switch adds
    "#anchor". Other switches (\\o tooltip and \\t frame, with their arguments; \\m, \\n, \\h) and
    format switches (\\*) are ignored. With neither a URL nor an anchor the target is "".
    """
    words = FIELD_WORD.findall(instruction)
    if not words or words[0].upper() != "HYPERLINK":
        return None
    url = anchor = None
    index = 1
    while index < len(words):
        word = words[index]
        index += 1
        if word.startswith("\\"):
            switch = word.casefold()
            if switch in HYPERLINK_ARGUMENT_SWITCHES and index < len(words) and not words[index].startswith("\\"):
                if switch == "\\l" and anchor is None:
                    anchor = field_argument(words[index])
                index += 1
        elif url is None:
            url = field_argument(word)
    return (url or "") + (f"#{anchor}" if anchor else "")


def ruby_parts(node: Element) -> tuple[list[Element], list[Element]]:
    """The content of a w:ruby's base text (w:rubyBase) and of its phonetic guide (w:rt)."""
    return ([child for part in node.findall("w:rubyBase", NS) for child in part],
            [child for part in node.findall("w:rt", NS) for child in part])


def with_guide(base: str, guide: str) -> str:
    """Ruby text as read: the base, then its guide in parentheses; a guide with no visible text
    (empty, or only spaces or breaks) shows nothing."""
    return f"{base}({guide})" if plain_text(guide).strip() else base


def plain(text: str) -> str:
    """``text`` without the marks around equation text, picture lines and superscript text."""
    return plain_text(text.replace(MATH_START, "").replace(MATH_END, ""))


def math_sentences(text: str) -> list[str]:
    """Sentence lines of ``text`` that never split inside an equation's [Math: …] text or a
    picture's [Image …] line.

    Each marked equation or picture is swapped for a short token while sentences are split, then put
    back without its marks, so splitting stays linear in the paragraph's length.
    """
    held: list[str] = []

    def hold(match: re.Match[str]) -> str:
        held.append(match[1])
        return f"{MATH_START}{len(held) - 1}{MATH_END}"

    lines = sentences(MATH_SPAN.sub(hold, text))
    if not held:
        return lines
    return [MATH_HELD.sub(lambda match: held[int(match[1])], line) for line in lines]


def math_children(node: Element) -> Iterator[Element]:
    """A math element's children in the accepted view, as ``equation_form`` reads them, without
    property elements (``m:*Pr``): those are read only by the structure they belong to."""
    for child in node:
        if child.tag in EQUATION_UNWRAPPED:
            yield from math_children(child)
        elif child.tag not in EQUATION_DROPPED and not (child.tag.startswith(f"{{{M}}}") and child.tag.endswith("Pr")):
            yield child


# A structure's arguments by local name (e, num, sub, …): each element and its normalised text.
MathArgs: TypeAlias = dict[str, list[tuple["Element", str]]]


def math_arg(args: MathArgs, name: str) -> str:
    """The first ``name`` argument's text, "" when there is none."""
    return args[name][0][1] if name in args else ""


def math_group(args: MathArgs, name: str) -> str:
    """An argument as an operand: parenthesised unless it is empty, a single atom, or one visible
    delimiter (``(a+b)`` is not wrapped again)."""
    if name not in args:
        return ""
    child, text = args[name][0]
    if not text or MATH_ATOM.fullmatch(text):
        return text
    content = list(math_children(child))
    if len(content) == 1 and content[0].tag == om("d") and all(delimiters(content[0])[::2]):
        return text
    return f"({text})"


def math_scripts(node: Element, args: MathArgs, hide: bool = False) -> str:
    """``_sub`` and ``^sup`` of a structure, each left out when empty (or hidden, for m:nary)."""
    sub = "" if hide and math_flag(node, "subHide") else math_group(args, "sub")
    sup = "" if hide and math_flag(node, "supHide") else math_group(args, "sup")
    return ("_" + sub if sub else "") + ("^" + sup if sup else "")


def delimiters(node: Element) -> tuple[str, str, str]:
    """An m:d's beginning, separator and ending characters."""
    return math_char(node, "begChr", "("), math_char(node, "sepChr", "|"), math_char(node, "endChr", ")")


def math_property(node: Element, name: str) -> Element | None:
    """The ``name`` property of a math structure, from its own m:<structure>Pr element."""
    props = node.find(node.tag + "Pr")
    return None if props is None else props.find(om(name))


def math_char(node: Element, name: str, default: str) -> str:
    """A character property (m:chr, m:begChr, …); an empty m:val means no character."""
    prop = math_property(node, name)
    value = None if prop is None else prop.get(om("val"))
    return default if value is None else value


def math_flag(node: Element, name: str) -> bool:
    """An on/off property (m:degHide, m:subHide, …); present without m:val means on."""
    prop = math_property(node, name)
    return prop is not None and on_off(prop.get(om("val"), "1"))


def equation_form(node: Element) -> list[Any]:
    """The accepted view of an equation as nested lists: tag, sorted attributes, text, children.

    Tracked deletions are dropped and insertions unwrapped; run formatting, control
    character formatting, revision IDs and markers are left out, so a formatting-only
    re-save keeps the same form. m:t text is kept exactly; other text is XML layout.
    """
    def children(parent: Element) -> Iterator[Element]:
        for child in parent:
            if child.tag in EQUATION_UNWRAPPED:
                yield from children(child)
            elif child.tag not in EQUATION_DROPPED:
                yield child
    attributes = sorted([key, value] for key, value in node.attrib.items()
                        if key not in EQUATION_IGNORED_ATTRIBUTES
                        and not key.rsplit("}", 1)[-1].startswith("rsid"))
    value = node.text or ""
    text = value if node.tag.rsplit("}", 1)[-1] == "t" else value.strip()
    return [node.tag, attributes, text, [equation_form(child) for child in children(node)]]


def equation_hash(node: Element) -> str:
    form = json.dumps(equation_form(node), ensure_ascii=False, separators=(",", ":"))
    return hashlib.sha256(form.encode("utf-8")).hexdigest()


def ch(name: str) -> str:
    return f"{{{CHART_NS}}}{name}"


# Axis IDs are arbitrary numbers that only link a chart group's axes to each other; LibreOffice
# writes new random ones on every save.
CHART_AXIS_IDS = frozenset({ch("axId"), ch("crossAx")})


def chart_form(space: Element) -> list[Any]:
    """A chart part as nested lists: tag, sorted attributes, text, children.

    Each c:axId and c:crossAx value becomes the order in which that value first appears in the
    part, so a save that only renumbers the axes keeps the same form while which axis crosses
    which still counts.
    """
    axes: dict[str, str] = {}

    def form(node: Element) -> list[Any]:
        attributes = sorted([key, value] for key, value in node.attrib.items())
        if node.tag in CHART_AXIS_IDS:
            attributes = [[key, axes.setdefault(value, str(len(axes))) if key == "val" else value]
                          for key, value in attributes]
        return [node.tag, attributes, node.text or "", [form(child) for child in node]]
    return form(space)


def chart_hash(space: Element) -> str:
    data = json.dumps(chart_form(space), ensure_ascii=False, separators=(",", ":"))
    return hashlib.sha256(data.encode("utf-8")).hexdigest()


def drawing_text(paragraphs: Iterable[Element]) -> str:
    """DrawingML text: each a:p's runs, fields and breaks (as a space), normalised, joined by a space."""
    found = []
    for para in paragraphs:
        parts: list[str] = []
        for child in para:
            if child.tag in {f"{{{A}}}r", f"{{{A}}}fld"}:
                parts.extend(t.text or "" for t in child.findall(f"{{{A}}}t"))
            elif child.tag == f"{{{A}}}br":
                parts.append(" ")
        found.append(normalize("".join(parts)))
    return " ".join(p for p in found if p)


def chart_points(cache: Element) -> dict[int, str]:
    """A string cache's (or literal's) point texts by index, normalised; the first point per index wins."""
    points: dict[int, str] = {}
    for point in cache.findall(ch("pt")):
        index = decimal(point.get("idx", ""))
        value = point.find(ch("v"))
        if index is not None:
            points.setdefault(index, normalize("" if value is None else value.text or ""))
    return points


def chart_text(tx: Element | None) -> str:
    """A chart label's text (c:tx): rich text, else a cached string reference, else a literal value."""
    if tx is None:
        return ""
    rich = tx.find(ch("rich"))
    if rich is not None:
        return drawing_text(rich.findall(f"{{{A}}}p"))
    cache = tx.find(f"{ch('strRef')}/{ch('strCache')}")
    if cache is not None:
        points = chart_points(cache)
        return normalize(" ".join(points[i] for i in sorted(points)))
    value = tx.find(ch("v"))
    return "" if value is None else normalize(value.text or "")


def chart_categories(cat: Element | None) -> list[str]:
    """A series's string category labels (c:cat) in index order; numeric and date categories have none.

    A multi-level category joins the points its levels hold at its index, from the outermost
    to the innermost, with " / ". An outer label is stored once, at the first category of its
    group, and is shown only there, so each point's text appears in one label at most and the
    labels are never longer than the cache that holds them.
    """
    if cat is None:
        return []
    for path in (f"{ch('strRef')}/{ch('strCache')}", ch("strLit")):
        cache = cat.find(path)
        if cache is not None:
            points = chart_points(cache)
            return [points[i] for i in sorted(points) if points[i]]
    cache = cat.find(f"{ch('multiLvlStrRef')}/{ch('multiLvlStrCache')}")
    if cache is None:
        return []
    # c:lvl elements run from the innermost level outwards.
    parts: dict[int, list[str]] = {}
    for level in reversed(cache.findall(ch("lvl"))):
        for index, text in chart_points(level).items():
            if text:
                parts.setdefault(index, []).append(text)
    return [" / ".join(parts[i]) for i in sorted(parts)]


def size_label(size: int) -> str:
    """A byte limit in the unit it is written in: "16 MiB", "1 GiB"."""
    return f"{size // 1024 // MIB} GiB" if size % (1024 * MIB) == 0 else f"{size // MIB} MiB"


def attr(node: Element, name: str, default: str = "") -> str:
    return node.get(w(name), default)


def symbol_text(node: Element) -> str | None:
    """A w:sym's character when its font is Symbol and its code is in SYMBOL_FONT, else None.

    Word writes the code in the font's private range (F020-F0FF); the same code without
    the F0 prefix (0020-00FF) is the same character.
    """
    code = attr(node, "char")
    if attr(node, "font").casefold() != "symbol" or not SYMBOL_CODE.fullmatch(code):
        return None
    value = int(code, 16)
    return SYMBOL_FONT.get(value - 0xF000 if 0xF020 <= value <= 0xF0FF else value)


def text_code(code: str) -> str | None:
    """The character a w:sym code names as text: a Unicode scalar value (one to four hex digits,
    any letter case) that is not a control character, a surrogate or in the Private Use Area,
    where symbol fonts put their glyphs. None otherwise."""
    if not SYMBOL_CODE.fullmatch(code):
        return None
    char = chr(int(code, 16))
    return None if unicodedata.category(char) in {"Cc", "Cs", "Co"} else char


def empty_pict(node: Element) -> bool:
    """Whether ``node`` is a w:pict with no child elements, which Word shows as nothing."""
    return node.tag == w("pict") and not len(node)


def decimal(value: str) -> int | None:
    """Read an ST_DecimalNumber (xsd:integer): a sign and leading zeroes are valid.

    At most ten significant digits, so a huge value cannot exceed int()'s digit limit.
    """
    match = re.fullmatch(r"([+-]?)0*([0-9]{1,10})", value.strip(" \t\r\n"))
    if match is None:
        return None
    return -int(match[2]) if match[1] == "-" else int(match[2])


def numbered(level: dict[str, Any]) -> bool:
    """Whether a recorded list level shows a number: a counting format whose level text holds a
    level placeholder such as "%1". Bullets, "none", unresolved levels and placeholder-free
    texts show no number."""
    kind = str(level["format"]).split(":", 1)[0]
    return kind not in {"bullet", "none", "unknown"} and re.search(r"%[1-9]", str(level["text"])) is not None


def para_id(value: str) -> str:
    """One spelling per w14:paraId (ST_LongHexNumber), so "00ab" and "00AB" match."""
    return value.strip(" \t\r\n").upper()


def on_off(value: str) -> bool:
    """Read an ST_OnOff value; anything other than a true spelling is false."""
    return value.strip(" \t\r\n") in {"1", "true", "on"}


def flag(node: Element | None) -> bool:
    """Read an on/off property such as w:titlePg: present and on unless its w:val says otherwise."""
    return node is not None and (node.get(w("val")) is None or on_off(attr(node, "val")))


def header_footer_label(kind: str, ref_type: str) -> str:
    """The label of a header or footer block, and its location in metadata: "header",
    "first-page header", "even-page footer", …"""
    return {"first": "first-page ", "even": "even-page "}.get(ref_type, "") + kind


def section_breaks(node: Element) -> Iterator[tuple[Element, Element]]:
    """Each body-level paragraph that ends a section, with its w:sectPr, in document order."""
    for child in node:
        if child.tag == w("p"):
            sect = child.find("w:pPr/w:sectPr", NS)
            if sect is not None:
                yield child, sect
        elif child.tag in SECTION_CONTAINERS:
            yield from section_breaks(child)


def number_id(value: str) -> str:
    """One spelling per numbering ID, so "1", "+1" and "01" name the same definition."""
    number = decimal(value)
    return value if number is None else str(number)


def override_levels(num: Element) -> set[int]:
    """The levels whose first w:lvlOverride on ``num`` (the one that applies) holds a
    startOverride or a replacement w:lvl, so using ``num`` at that level restarts its count."""
    overridden: set[int] = set()
    restarting: set[int] = set()
    for override in num.findall("w:lvlOverride", NS):
        number = decimal(attr(override, "ilvl"))
        if number is None or number < 0 or number in overridden:
            continue
        overridden.add(number)
        if override.find("w:startOverride", NS) is not None or override.find("w:lvl", NS) is not None:
            restarting.add(number)
    return restarting


def note_key(reference: Element) -> tuple[str, str]:
    """A footnote or endnote reference's note, as (kind, ID)."""
    kind = "footnote" if reference.tag == w("footnoteReference") else "endnote"
    return kind, number_id(attr(reference, "id"))


def note_block(kind: str, text: str) -> str:
    """A note's text between [Footnote] and [/Footnote] (or [Endnote]) markers."""
    label = kind.title()
    return "\n\n".join((f"[{label}]", text or "(empty)", f"[/{label}]"))


def mark_revisions(paragraph: Element) -> list[Element]:
    """The tracked changes to a paragraph's mark (w:ins, w:del, w:moveFrom, w:moveTo in w:pPr/w:rPr)."""
    marks = paragraph.find("w:pPr/w:rPr", NS)
    return [] if marks is None else [mark for mark in marks if mark.tag in DELETED_MARKS | INSERTED_MARKS]


def drop_cap(paragraph: Element) -> bool:
    """Whether a paragraph is a drop cap: Word moves a paragraph's dropped first letter (or
    word) into a frame paragraph of its own (w:pPr/w:framePr with w:dropCap ``drop`` or
    ``margin``), which still reads as the start of the next paragraph. ``none`` and a frame
    without w:dropCap are ordinary paragraphs."""
    frame = paragraph.find("w:pPr/w:framePr", NS)
    return frame is not None and attr(frame, "dropCap") in DROP_CAPS


def joined_paragraph(children: list[Element], index: int) -> int | None:
    """Where Word's accepted view joins ``children[index]``: the index of the next paragraph in
    the same container when this one is a paragraph whose mark is a tracked deletion, or a drop
    cap (see drop_cap), else None.

    Only markers without text (comment ranges, bookmarks, proofing marks) may sit between
    them; a section break (w:pPr/w:sectPr) or anything else (a table, a content control, a
    block-level tracked change, an equation, or the container's end) ends the chain, so a join
    never crosses a section or container.
    """
    if (children[index].tag != w("p")
            or children[index].find("w:pPr/w:sectPr", NS) is not None
            or not (drop_cap(children[index])
                    or any(mark.tag in DELETED_MARKS for mark in mark_revisions(children[index])))):
        return None
    for following in range(index + 1, len(children)):
        tag = children[following].tag
        if tag == w("p"):
            return following
        if tag not in JOIN_TRANSPARENT:
            return None
    return None


def cell_text(text: str) -> str:
    """A flat row cell's text with ``\\`` and ``|`` escaped, and a leading ``[span=`` or
    ``[vertical-merge=`` escaped as ``\\[``, so no text reads as a delimiter or a merge prefix."""
    escaped = text.replace("\\", "\\\\").replace("|", "\\|")
    return "\\" + escaped if escaped.startswith(MERGE_PREFIXES) else escaped


def merge_value(value: str) -> str:
    """A gridSpan or vMerge value inside its [span=…] or [vertical-merge=…] prefix, escaped so
    the prefix ends at its first unescaped ``]``."""
    return value.replace("\\", "\\\\").replace("|", "\\|").replace("]", "\\]")


def row_line(cells: list[tuple[str | None, str | None, str]]) -> str:
    """A flat table row as one prose line: each cell's merge prefixes, then its escaped text,
    between `` | `` delimiters. Cells are (gridSpan value, vMerge value, rendered text)."""
    shown = []
    for span, merge, text in cells:
        prefix = "" if span is None else f"{MERGE_PREFIXES[0]}{merge_value(span)}] "
        prefix += "" if merge is None else f"{MERGE_PREFIXES[1]}{merge_value(merge)}] "
        shown.append(prefix + cell_text(text))
    return "| " + " | ".join(shown) + " |"


def skipped_columns(props: Element | None, name: str, cap: int) -> int:
    """A row's own w:gridBefore or w:gridAfter count (``name``) from its w:trPr, at most ``cap``.

    Only a direct child counts, never the old value inside a w:trPrChange, and only a positive
    integer value: a missing, zero, negative or non-integer one counts as 0."""
    node = None if props is None else props.find(f"w:{name}", NS)
    value = "" if node is None else attr(node, "val")
    if not (value.isascii() and value.isdigit()):
        return 0
    digits = value.lstrip("0")
    # More than nine digits is over any cap; int() of a very long string is slow or refused.
    return cap if len(digits) > 9 else min(cap, int(digits or "0"))


def row_marks(row: Element) -> list[Element]:
    """A table row's tracked insertion or deletion (w:ins, w:del in w:trPr): prose shows an
    inserted row and leaves a deleted one out, recording the tracked changes inside either."""
    props = row.find("w:trPr", NS)
    return [] if props is None else [mark for mark in props if mark.tag in {w("ins"), w("del")}]


def represented_marks(container: Element) -> Iterator[Element]:
    """The paragraph-mark changes among ``container``'s paragraphs that prose applies: every
    inserted mark, which starts a paragraph as prose does, and each deleted mark that joins
    its paragraph to the next."""
    children = list(container)
    for index, child in enumerate(children):
        if child.tag == w("p"):
            joined = joined_paragraph(children, index) is not None
            yield from (mark for mark in mark_revisions(child) if joined or mark.tag in INSERTED_MARKS)


# An image's (alt text, alt title), each whitespace-normalised and "" when absent.
AltText: TypeAlias = tuple[str, str]


def alt_text(node: Element, inherited: AltText) -> AltText:
    """The alt text images inside ``node`` have, given what its ancestors set.

    A drawing's wp:docPr comes first, then the picture's own pic:cNvPr; a VML shape's
    alt attribute; group members only have their own.
    """
    if node.tag in DRAWINGS:
        props = node.find(f"{{{WP}}}docPr")
        return ("", "") if props is None else (normalize(props.get("descr", "")), normalize(props.get("title", "")))
    if node.tag in GROUPS:
        return "", ""
    if node.tag == PICTURE:
        props = node.find(f"{{{PIC}}}nvPicPr/{{{PIC}}}cNvPr")
        if props is None:
            return inherited
        return (inherited[0] or normalize(props.get("descr", "")), inherited[1] or normalize(props.get("title", "")))
    if node.tag.startswith(f"{{{VML}}}") and "alt" in node.attrib:
        return normalize(node.get("alt", "")), ""
    return inherited


def picture_drawing(node: Element) -> bool:
    """Whether ``node`` is a w:drawing whose every graphic holds only pictures (pic:pic)."""
    if node.tag != w("drawing"):
        return False
    frames = list(node.iter(GRAPHIC_DATA))
    return bool(frames) and all(len(frame) and all(item.tag == PICTURE for item in frame) for frame in frames)


def vml_presentation(node: Element, allowed: frozenset[str]) -> bool:
    """Whether ``node`` is presentation markup among ``allowed`` that holds no content of its own:
    nothing below it but a v:formulas element's v:f formulas, and, for a v:fill, no image."""
    if node.tag not in allowed:
        return False
    if node.tag == VML_FILL and (any(key in node.attrib for key in VML_FILL_IMAGE)
                                 or node.get("type") in {"frame", "tile", "pattern"}):
        return False
    return all(child.tag == VML_FORMULA and not len(child) for child in node) if node.tag == VML_FORMULAS else not len(node)


def vml_picture_shape(node: Element) -> bool:
    """Whether ``node`` is a v:shape holding exactly one v:imagedata with an r:id or o:relid, and
    otherwise only presentation markup (stroke, path, formulas, shadow, lock, wrapping, a plain fill)."""
    if node.tag != VML_SHAPE:
        return False
    images = [child for child in node if child.tag == IMAGEDATA]
    return (len(images) == 1 and not len(images[0])
            and bool(images[0].get(f"{{{R}}}id") or images[0].get(O_RELID))
            and all(child.tag == IMAGEDATA or vml_presentation(child, VML_PICTURE_PARTS) for child in node))


def picture_pict(node: Element) -> bool:
    """Whether ``node`` is a w:pict holding only legacy VML pictures: shape types (v:shapetype with
    their usual stroke, formulas, path and lock) and at least one v:shape that vml_picture_shape accepts."""
    if node.tag != w("pict"):
        return False
    shapes = [child for child in node if child.tag != VML_SHAPETYPE]
    return (bool(shapes) and all(vml_picture_shape(shape) for shape in shapes)
            and all(vml_presentation(part, VML_SHAPETYPE_PARTS)
                    for shapetype in node if shapetype.tag == VML_SHAPETYPE for part in shapetype))


def picture_only(node: Element) -> bool:
    """Whether ``node`` is a w:drawing holding only pictures or a w:pict holding only VML pictures."""
    return picture_drawing(node) or picture_pict(node)


def picture_shapes(node: Element) -> list[Element]:
    """The pictures of a picture_only element, in document order: its pic:pic or v:shape elements."""
    return list(node.iter(PICTURE)) if node.tag == w("drawing") else [child for child in node if child.tag == VML_SHAPE]


def textless_drawing(node: Element) -> bool:
    """Whether ``node`` is a w:drawing whose every graphic holds only DrawingML shapes (wps:wsp,
    connectors included) with no text box, linked text box, picture fill or ink."""
    if node.tag != w("drawing"):
        return False
    frames = list(node.iter(GRAPHIC_DATA))
    return (bool(frames) and all(len(frame) and all(item.tag == WPS_SHAPE for item in frame) for frame in frames)
            and not any(item.tag in WPS_CONTENT or item.tag.endswith("}contentPart") for item in node.iter()))


def vml_textless(node: Element) -> bool:
    """Whether every element below ``node`` is VML presentation markup (VML_SHAPE_PARTS) that points
    at no image, and no v:fill below it is an image fill."""
    for part in node.iter():
        if part is node:
            continue
        if part.tag not in VML_SHAPE_PARTS or any(key in part.attrib for key in VML_REFERENCES):
            return False
        if part.tag == VML_FILL and part.get("type") in {"frame", "tile", "pattern"}:
            return False
    return True


def textless_pict(node: Element) -> bool:
    """Whether ``node`` is a w:pict holding only shape types and at least one VML shape (v:rect,
    v:line, v:shape, …, a horizontal line included) with no text box, picture, image fill or
    WordArt: nothing below them but presentation markup (see vml_textless)."""
    if node.tag != w("pict"):
        return False
    shapes = [child for child in node if child.tag != VML_SHAPETYPE]
    return (bool(shapes) and all(shape.tag in VML_SHAPES and not any(key in shape.attrib for key in VML_REFERENCES)
                                 for shape in shapes)
            and all(vml_textless(child) for child in node))


def textless_shape(node: Element) -> bool:
    """Whether ``node`` is a w:drawing or w:pict holding only shapes without text."""
    return textless_drawing(node) or textless_pict(node)


def shape_alts(node: Element, alt: AltText = ("", "")) -> Iterator[AltText]:
    """The alt text of each shape in a textless_shape element, in document order: a drawing's
    wp:docPr, a VML shape's alt."""
    alt = alt_text(node, alt)
    if node.tag == WPS_SHAPE or node.tag in VML_SHAPES:
        yield alt
        return
    for child in node:
        yield from shape_alts(child, alt)


def bracket_label(description: str, title: str) -> str:
    """An alt text label for a [Kind: label] line: the description, else the title, with ``\\``
    and ``]`` escaped."""
    return (description or title).replace("\\", "\\\\").replace("]", "\\]")


def shape_line(alt: AltText) -> str:
    """A shape's prose: ``[Shape: <label>]`` from its alt text (see bracket_label), or ``[Shape]``."""
    label = bracket_label(*alt)
    return f"[Shape: {label}]" if label else "[Shape]"


def form_controls(node: Element) -> list[Element]:
    """The w:control elements of a w:object or w:pict that holds ActiveX form controls and, beside
    them, only VML markup (their previews: v:shapetype, a v:shape with v:imagedata) with no text
    box or OLE object; [] for anything else."""
    if node.tag not in CONTROL_WRAPPERS:
        return []
    controls = [child for child in node if child.tag == CONTROL]
    if not controls or any(child.tag != CONTROL and not child.tag.startswith(f"{{{VML}}}") for child in node):
        return []
    if any(item.tag in {w("txbxContent"), OLE_OBJECT} for item in node.iter()):
        return []
    return controls


def relationship_ids(node: Element) -> Iterator[str]:
    """The relationship IDs ``node``'s own attributes refer to (r:id, r:embed, o:relid, …)."""
    for key, value in node.attrib.items():
        if key.startswith(f"{{{R}}}") or key == O_RELID:
            yield value


def branch_drawings(branch: Element) -> list[Element] | None:
    """The drawings of an mc:AlternateContent copy holding only w:drawing and w:pict elements
    (directly or in w:r runs with no other content than w:rPr), else None."""
    drawings: list[Element] = []
    for child in branch:
        if child.tag in {w("drawing"), w("pict")}:
            drawings.append(child)
        elif child.tag == w("r"):
            items = [item for item in child if item.tag != w("rPr")]
            if not items or any(item.tag not in {w("drawing"), w("pict")} for item in items):
                return None
            drawings.extend(items)
        else:
            return None
    return drawings or None


def picture_line(entry: dict[str, Any]) -> str:
    """A picture's prose: ``[Image <hash>: <label>]`` from its recorded image entry, where the hash
    is the first 8 hex digits of its media part's SHA-256, or ``linked`` for an external picture
    and ``missing`` for one whose relationship or media part is missing; the label is its alt
    text, else its alt title, with ``\\`` and ``]`` escaped, and left out when it has neither."""
    sha = entry.get("sha256")
    kind = sha[:8] if sha else "linked" if "target" in entry else "missing"
    label = bracket_label(entry.get("alt") or "", entry.get("alt_title") or "")
    return f"[Image {kind}: {label}]" if label else f"[Image {kind}]"


def run_properties(properties: Element | None) -> dict[str, Any]:
    """The strike and double strike (bool), w:vertAlign value (str) and w:lang/@w:val (str,
    "lang") a w:rPr sets directly. A w:lang without w:val (only w:eastAsia or w:bidi) sets no
    language."""
    found: dict[str, Any] = {}
    if properties is None:
        return found
    for name in STRIKES:
        node = properties.find(f"w:{name}", NS)
        if node is not None:
            found[name] = flag(node)
    vertical = properties.find("w:vertAlign", NS)
    if vertical is not None:
        found["vertAlign"] = attr(vertical, "val").strip()
    language = properties.find("w:lang", NS)
    if language is not None and (value := attr(language, "val").strip()):
        found["lang"] = value
    return found


def formatted_spans(fragments: list[tuple[str, str | None, str | None]]) -> list[tuple[int, int, int, str]]:
    """The (start, stop, axis, kind) spans of neighbouring fragments of one kind, by text offset:
    axis 1 is strike, axis 2 vertical alignment, each spanned on its own."""
    spans = []
    for axis in (1, 2):
        offset, begin, kind = 0, 0, None
        for fragment in fragments:
            value = fragment[axis]
            if value != kind:
                if kind is not None:
                    spans.append((begin, offset, axis, kind))
                begin, kind = offset, value
            offset += len(fragment[0])
        if kind is not None:
            spans.append((begin, offset, axis, kind))
    return spans


@dataclass
class OpenField:
    """A complex field read up to its end: its instruction so far, the form state of a legacy
    form field, whether its code part (begin to separate) is still being read, and whether it is
    hidden, because it began inside another field's code or inside a hidden field, or because it
    is a volatile field whose result its token replaces."""
    instruction: list[str]
    form: dict[str, Any] | None
    hidden: bool
    code: bool = True
    # A volatile field past its separate: its result is hidden behind its token.
    volatile: bool = False
    # Locked against updates (w:fldLock on its begin), so a SEQ, STYLEREF, LISTNUM or
    # AUTONUM field keeps its saved result.
    locked: bool = False
    # Where its result starts in the story text, once its separate is read.
    result: int | None = None


class DocumentError(ValueError):
    """An input is unavailable or cannot be safely interpreted."""


@dataclass
class Extraction:
    prose: str
    metadata: dict[str, Any]

    def outputs(self) -> dict[str, bytes]:
        return {
            ".prose.md": self.prose.encode("utf-8"),
            ".meta.json": (json.dumps(self.metadata, ensure_ascii=False, indent=2,
                                      sort_keys=True) + "\n").encode("utf-8"),
        }


class Reader:
    def __init__(self, package: ZipFile) -> None:
        self.package = package
        self.names = set(package.namelist())
        self.warnings: set[str] = {
            "Formatting and page layout are not compared; unchanged prose is not an identical document."
        }
        self.review: list[dict[str, str | int | bool | None]] = []
        self.links: list[dict[str, str]] = []
        self.fields: list[dict[str, Any]] = []
        self.styles: dict[str, Element] = {}
        # w:num by numId and w:abstractNum by abstractNumId; the first definition wins.
        self.nums: dict[str, Element] = {}
        self.abstract_nums: dict[str, Element] = {}
        # Numbering instance -> list entry; insertion order is first use, so ordinals ignore raw IDs.
        self.lists: dict[str, dict[str, Any]] = {}
        # Word counts list items per numbering instance, not per numId (see list_instance): each
        # used numId's abstractNumId (None when unresolvable), its unfired overriding levels, the
        # instance each abstractNumId currently counts in, and each used numId's recorded format
        # per level.
        self.num_abstracts: dict[str, str | None] = {}
        self.num_overrides: dict[str, set[int]] = {}
        self.abstract_instances: dict[str, str] = {}
        self.level_formats: dict[tuple[str | None, int], dict[str, Any]] = {}
        # Which list each list item belongs to, run-length encoded in traversal order.
        self.list_runs: list[dict[str, Any]] = []
        # List items and explicit line breaks rendered so far, so a table cell holding one keeps
        # its row in block form even if normalization drops the break.
        self.block_items = 0
        # (empty) cells shown so far for skipped grid columns, bounded by MAX_SKIPPED_GRID_CELLS.
        self.skipped_grid_cells = 0
        # Image references in traversal order, and hashed part (media, or the part a chart,
        # diagram, embedded object or imported chunk points to) -> (sha256, size).
        self.images: list[dict[str, Any]] = []
        self.media: dict[str, tuple[str, int]] = {}
        # Equation, symbol and object part fingerprints in traversal order.
        self.objects: list[dict[str, str | None]] = []
        # Form controls: activeX part -> (class ID, fingerprint), the activeX parts and the
        # binary parts they point to (fingerprinted, so they do not warn), the w:object or w:pict
        # of each control shown, the parts their previews point to, and each story part holding
        # one -> its whole tree, where other references to those previews are looked for.
        self.control_hashes: dict[str, tuple[str | None, str | None]] = {}
        self.control_parts: set[str] = set()
        self.control_wrappers: set[Element] = set()
        self.control_previews: set[str] = set()
        self.control_roots: dict[str, Element] = {}
        # The story part being read and its whole tree (a notes part, not one note).
        self.source = "word/document.xml"
        self.root: Element | None = None
        self.part_roots: dict[str, Element] = {}
        # Inside an unselected mc:AlternateContent copy whose prose is still read.
        self.unselected = 0
        # Open complex fields, innermost last.
        self.field_stack: list[OpenField] = []
        # Inside a w:fldSimple whose result is hidden, because it sits in another field's code.
        self.hidden_simple = 0
        # Inside a volatile w:fldSimple, whose result its token replaces.
        self.volatile_simple = 0
        # Open fields below this index belong to the story enclosing a text box being read,
        # so they do not hide the box's own fields.
        self.field_base = 0
        self.part = "word/document.xml"
        self.rels: Relationships = {}
        self.features: Counter[str] = Counter()
        # Text boxes found while reading a paragraph, rendered as blocks after it, and the
        # [Chart] and [Diagram] blocks of charts and SmartArt diagrams, already rendered.
        self.anchored: list[list[Element | str]] = []
        # Diagram data part -> its outline lines, or None when it has no text-bearing points.
        self.diagram_outlines: dict[str, list[str] | None] = {}
        # Chart part -> its label lines; empty when it has none.
        self.chart_labels: dict[str, list[str]] = {}
        # Chart part -> its parsed tree, shared by its fingerprint and its [Chart] block.
        self.chart_trees: dict[str, Element] = {}
        # Chart part -> its fingerprint.
        self.chart_hashes: dict[str, str] = {}
        # The current story part's rendered text in fragments, in the accepted view, so a
        # comment range is the fragments between the offsets of its start and end markers.
        self.story: list[str] = []
        # Open comment range ID -> fragment offset of its start, for the current part.
        self.open_ranges: dict[str, int] = {}
        # While a ruby is read: the ranges that ended inside it, (ID, start offset), closed once
        # its story text is in reading order.
        self.ruby_closes: list[tuple[str, int]] | None = None
        # Comment ID -> (anchored text, part holding the range start); the first range wins.
        self.comment_ranges: dict[str, tuple[str, str]] = {}
        # Comment ID -> part of its first w:commentReference, for comments without a range.
        self.comment_refs: dict[str, str] = {}
        # Uncompressed bytes of every part parsed so far, bounded by MAX_PARSED_TOTAL_BYTES.
        self.parsed_bytes = 0
        # Story part -> its relationships, parsed once however many notes render from it.
        self.part_rels: dict[str, Relationships] = {}
        # Footnote and endnote by (kind, ID), the first of each ID in part order, and the kinds
        # that have a notes part. Raw note IDs only match references; they are never shown.
        self.notes: dict[tuple[str, str], Element] = {}
        self.note_kinds: set[str] = set()
        # The notes shown after a reference, by (kind, ID), each -> its placeholder number, in
        # reference order; and the notes referenced only where nothing shows (tracked deletions,
        # fields nested in another field's code), which are not unreferenced.
        self.note_refs: dict[tuple[str, str], int] = {}
        self.unshown_notes: set[tuple[str, str]] = set()
        # While a note's own text is read, a reference in it shows its marker only.
        self.in_note = False
        # Body paragraph ending a section -> its section boundary's placeholder, for the
        # boundaries that show header or footer blocks.
        self.section_ends: dict[Element, str] = {}
        # Strikethrough, superscript and subscript spans in read order (metadata["formatting"]).
        self.formatting: list[dict[str, str]] = []
        # The visible text of each paragraph being read, innermost last, as (text, strike kind,
        # vertical kind) fragments; a fragment's kinds are None where none applies or is recorded.
        self.fragments: list[list[tuple[str, str | None, str | None]]] = []
        # The kinds of the run being read, and the paragraph style its paragraph applies.
        self.run_kinds: tuple[str | None, str | None] = (None, None)
        self.paragraph_style = ""
        # The mark put before each full stop of the run being read: ORDINAL_STOP in an ordinal-dot
        # language (prose.ORDINAL_LANGUAGES), TURKISH_STOP in Turkish, and "" in any other.
        self.run_stop_mark = ""
        # Inside text whose run formatting is not recorded: note references and equations.
        self.unformatted = 0
        # Inside a w:fldSimple, whose result, like a complex field's, is not recorded either.
        self.simple_fields = 0
        # Run properties from styles.xml: w:docDefaults, the default paragraph and character
        # styles, and each style's resolved strike, double strike and w:vertAlign, by style ID.
        self.run_defaults: Element | None = None
        self.default_run_properties: dict[str, Any] | None = None
        self.default_styles: dict[str, str] = {}
        self.style_runs: dict[str, dict[str, Any]] = {}
        # Font name (casefolded) -> its w:charset value in the font table, or None when the table
        # gives none; the first entry of a name wins. Read when the first w:sym needs it.
        self.font_charsets: dict[str, str | None] | None = None

    def xml(self, name: str) -> Element:
        # Reading at most the declared size bounds memory, so check that size first. Reading
        # exactly that many bytes, not to the end, also bounds each inflate step: ZipFile.read
        # inflates a whole deflate stream in one step, so a part declaring a small size could
        # expand to gigabytes before being cut to its size and failing its CRC check.
        size = self.package.getinfo(name).file_size if name in self.names else 0
        if size > MAX_PARSED_PART_BYTES:
            raise DocumentError(f"{name} is {size} bytes uncompressed; parsed parts are limited to "
                                f"{size_label(MAX_PARSED_PART_BYTES)} each")
        self.parsed_bytes += size
        if self.parsed_bytes > MAX_PARSED_TOTAL_BYTES:
            raise DocumentError(f"cannot parse {name}: parsed parts exceed the "
                                f"{size_label(MAX_PARSED_TOTAL_BYTES)} total safety limit")
        try:
            with self.package.open(name) as stream:
                data = stream.read(size)
            return ET.fromstring(data)
        except Exception as exc:
            raise DocumentError(f"cannot parse {name}: {exc}") from exc

    def hash_part(self, name: str) -> tuple[str, int]:
        """SHA-256 and size of a part, read in fixed-size chunks so memory stays bounded."""
        digest = hashlib.sha256()
        size = 0
        try:
            with self.package.open(name) as stream:
                while chunk := stream.read(HASH_CHUNK_BYTES):
                    digest.update(chunk)
                    size += len(chunk)
        except Exception as exc:  # e.g. zlib.error for corrupt compressed data
            raise DocumentError(f"cannot read {name}: {exc}") from exc
        return digest.hexdigest(), size

    def relationships(self, part: str) -> Relationships:
        if part in self.part_rels:
            return self.part_rels[part]
        path = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
        result: Relationships = self.part_rels.setdefault(part, {})
        if path not in self.names:
            return result
        for rel in self.xml(path):
            target = rel.get("Target", "")
            external = rel.get("TargetMode") == "External"
            if not external:
                target = posixpath.normpath(posixpath.join(posixpath.dirname(part), target))
                target = target.lstrip("/")
                if target.startswith("../"):
                    raise DocumentError(f"relationship escapes package: {path}")
            result[rel.get("Id")] = (rel.get("Type", "").rsplit("/", 1)[-1], target, external)
        return result

    def last_paragraph_id(self, comment: Element) -> str:
        """The w14:paraId of a comment's last paragraph, which w15:commentEx refers to.

        Paragraphs inside text boxes are not the comment's own paragraphs.
        """
        boxed = {p for box in comment.iter(w("txbxContent")) for p in box.iter(w("p"))}
        own = [p for p in comment.iter(w("p")) if p not in boxed]
        return para_id(own[-1].get(f"{{{W14}}}paraId", "")) if own else ""

    def warn(self, message: str) -> None:
        self.warnings.add(message)

    def font_table(self) -> dict[str, str | None]:
        """The font table's character set by font name (casefolded), from the part
        ``word/document.xml`` relates to as its font table, or ``word/fontTable.xml``.

        A missing or unreadable table is an empty one, so fonts fall back to SYMBOL_FONTS.
        """
        if self.font_charsets is None:
            self.font_charsets = {}
            targets = [target for kind, target, external in self.relationships("word/document.xml").values()
                       if kind == "fontTable" and not external]
            name = next((target for target in sorted(targets) if target in self.names), "word/fontTable.xml")
            if name in self.names:
                try:
                    table = self.xml(name)
                except DocumentError:
                    table = None
                for font in [] if table is None else table.findall("w:font", NS):
                    charset = font.find("w:charset", NS)
                    self.font_charsets.setdefault(attr(font, "name").casefold(),
                                                  None if charset is None else attr(charset, "val"))
        return self.font_charsets

    def symbol_font(self, font: str) -> bool:
        """Whether ``font`` draws glyphs rather than the letters its codes name: the font table
        gives it the symbol character set, or gives no character set and it is in SYMBOL_FONTS."""
        charset = self.font_table().get(font.casefold())
        return charset.upper() == SYMBOL_CHARSET if charset is not None else font.casefold() in SYMBOL_FONTS

    def font_text(self, node: Element) -> str | None:
        """A w:sym's character when it is text written one character at a time: its font is not
        a symbol font and its code names a character (text_code). None otherwise; the Symbol
        font's characters are symbol_text's."""
        font = attr(node, "font")
        if font.casefold() == "symbol":
            return None
        char = text_code(attr(node, "char"))
        return None if char is None or self.symbol_font(font) else char

    def raw_text(self, node: Element) -> str:
        # Start from a local copy of this story's open fields (after a sentinel for any enclosing
        # w:fldSimple), so tracked changes spanning a field's separate or end update volatile and
        # nested-code state without mutating self.field_stack.
        fields = [OpenField([], None, self.hidden_simple > 0, code=False, volatile=self.volatile_simple > 0),
                  *(OpenField(list(field.instruction), None, field.hidden, field.code, field.volatile, field.locked)
                    for field in self.field_stack[self.field_base:])]
        return normalize(self.raw_pieces(node, fields))

    def raw_pieces(self, node: Element, fields: list[OpenField]) -> str:
        """The text and deleted text in ``node``, tabs and line breaks as spaces and ruby as in
        prose, reading only the rendered copy of a text box.

        Fields are read as in prose for volatile fields only: one shows its token, not its
        result, and none when nested in another field's code. ``fields`` holds the fields open
        so far, innermost last, after a sentinel for any enclosing w:fldSimple.
        """
        hiding = any(field.volatile for field in fields)
        in_code = any(field.code or field.hidden for field in fields)
        if node.tag in {w("t"), w("delText")}:
            return "" if hiding else node.text or ""
        if node.tag == w("fldChar"):
            kind = attr(node, "fldCharType")
            if kind == "begin":
                fields.append(OpenField([], None, in_code, locked=on_off(attr(node, "fldLock"))))
            elif kind == "separate" and len(fields) > 1 and fields[-1].code:
                field = fields[-1]
                field.code = False
                if (token := volatile_token("".join(field.instruction), field.locked)) is not None:
                    field.volatile = True
                    return "" if hiding or field.hidden else token
            elif kind == "end" and len(fields) > 1:
                fields.pop()
            return ""
        if node.tag in {w("instrText"), w("delInstrText")}:
            if len(fields) > 1 and fields[-1].code:
                fields[-1].instruction.append(node.text or "")
            return ""
        if node.tag == w("fldSimple") and (token := volatile_token(attr(node, "instr"),
                                                                    on_off(attr(node, "fldLock")))) is not None:
            return "" if hiding or in_code else token
        if hiding and node.tag in {w("sym"), w("ruby"), *SPACES}:
            return ""
        if node.tag in SPACES:
            return " "
        if node.tag == w("sym"):
            return self.font_text(node) or symbol_text(node) or ""
        if node.tag == w("ruby"):
            base, guide = ruby_parts(node)
            return with_guide("".join(self.raw_pieces(child, fields) for child in base),
                              "".join(self.raw_pieces(child, fields) for child in guide))
        branch = self.branch(node) if node.tag == f"{{{MC}}}AlternateContent" else None
        return "".join(self.raw_pieces(child, fields) for child in (branch if branch is not None else node))

    def branch(self, alternate: Element) -> Element | None:
        """The one copy of an mc:AlternateContent text box or equation to render, or None.

        Word stores a modern text box (DrawingML in mc:Choice, VML in mc:Fallback) and a
        compatibility-wrapped equation twice; text boxes take precedence when present.
        """
        def pick(tags: frozenset[str]) -> Element | None:
            def has(node: Element) -> bool:
                return any(d.tag in tags for d in node.iter())
            choice = next((c for c in alternate if c.tag == f"{{{MC}}}Choice" and has(c)), None)
            if choice is not None:
                return choice
            fallback = alternate.find(f"{{{MC}}}Fallback")
            return fallback if fallback is not None and has(fallback) else None
        found = pick(frozenset({w("txbxContent")}))
        return found if found is not None else pick(EQUATIONS)

    def text_boxes(self, node: Element) -> list[Element]:
        """Outermost rendered w:txbxContent elements in document order; nested ones render inside them."""
        if node.tag == w("txbxContent"):
            return [node]
        if node.tag == f"{{{MC}}}AlternateContent":
            branch = self.branch(node)
            return self.text_boxes(branch) if branch is not None else []
        return [box for child in node for box in self.text_boxes(child)]

    def unrendered_shape_parts(self, node: Element, rendered: frozenset[Element] = frozenset()) -> bool:
        """Whether a shape holding text boxes or ``rendered`` charts and diagrams also holds
        pictures, charts or diagrams outside them."""
        if node.tag == w("txbxContent") or node in rendered:
            return False
        # Only the copy whose text boxes, images and objects are read, so a chart's picture in
        # mc:Fallback is not a part of its own.
        if node.tag == f"{{{MC}}}AlternateContent" and (branch := self.image_branch(node)) is not None:
            return self.unrendered_shape_parts(branch, rendered)
        return (node.tag.rsplit("}", 1)[-1] in UNRENDERED_SHAPE_PARTS
                or any(self.unrendered_shape_parts(child, rendered) for child in node))

    def image_refs(self, node: Element, alt: AltText = ("", ""),
                   picture: Element | None = None) -> Iterator[tuple[list[str | None], AltText, Element | None]]:
        """Relationship IDs and alt text of each image in ``node``, in document order, with the
        pic:pic or VML v:shape holding it (None for an image in neither).

        Text box content is skipped (it is read when the box renders), and only one
        copy of an mc:AlternateContent is read: the text box branch, else the first
        mc:Choice, else mc:Fallback.
        """
        if node.tag == w("txbxContent"):
            return
        if node.tag == f"{{{MC}}}AlternateContent":
            branch = self.image_branch(node)
            if branch is not None:
                yield from self.image_refs(branch, alt, picture)
            return
        alt = alt_text(node, alt)
        if node.tag in {PICTURE, VML_SHAPE}:
            picture = node
        if node.tag in {BLIP, SVG_BLIP}:
            yield [node.get(f"{{{R}}}embed"), node.get(f"{{{R}}}link")], alt, picture
        elif node.tag == IMAGEDATA:
            yield [node.get(f"{{{R}}}id") or node.get(O_RELID)], alt, picture
        for child in node:
            yield from self.image_refs(child, alt, picture)

    def image_branch(self, alternate: Element) -> Element | None:
        """The one copy of an mc:AlternateContent whose images are recorded."""
        branch = self.branch(alternate)
        if branch is None:
            branch = next((c for c in alternate if c.tag == f"{{{MC}}}Choice"), alternate.find(f"{{{MC}}}Fallback"))
        return branch

    def record_images(self, node: Element) -> list[tuple[Element | None, dict[str, Any]]]:
        """Record each image in ``node`` by content hash (internal) or target (external), and its
        alt text; return each entry with the pic:pic or v:shape holding it, for its picture line.

        In an unselected mc:AlternateContent copy, whose prose is still read, only the images of
        a picture drawing or VML picture are read, for its picture lines, and they are neither
        recorded nor noted.
        """
        recording = not self.unselected
        if not recording and self.picture_drawings(node) is None:
            return []
        found: list[tuple[Element | None, dict[str, Any]]] = []
        for ids, (description, title), picture in self.image_refs(node):
            entry: dict[str, Any] = {"part": self.part}
            missing = False
            for rid in filter(None, ids):
                rel = self.rels.get(rid)
                if rel is not None and rel[2]:
                    entry["target"] = rel[1]  # never fetched, like hyperlinks
                elif rel is not None and rel[1] in self.names:
                    if rel[1] not in self.media:
                        self.media[rel[1]] = self.hash_part(rel[1])
                    entry["sha256"], entry["bytes"] = self.media[rel[1]]
                else:
                    missing = True
                    entry.setdefault("sha256", None)
            if len(entry) == 1:  # no relationship ID at all
                missing = True
                entry["sha256"] = None
            # Only when present, so documents without alt text keep their companions.
            if description:
                entry["alt"] = description
            if title:
                entry["alt_title"] = title
            found.append((picture, entry))
            if recording:
                if missing:
                    self.warn(MISSING_IMAGE_NOTE)
                self.images.append(entry)
                self.warn(IMAGE_NOTE)
        return found

    def drawings_of(self, node: Element, kind: Callable[[Element], bool]) -> list[Element] | None:
        """The drawings of a w:drawing or w:pict that ``kind`` accepts, or of an mc:AlternateContent
        whose chosen copy holds only such drawings (directly or in runs with nothing else but
        w:rPr); None for anything else."""
        if node.tag in {w("drawing"), w("pict")}:
            drawings: list[Element] | None = [node]
        else:
            copy = self.image_branch(node) if node.tag == f"{{{MC}}}AlternateContent" else None
            drawings = None if copy is None else branch_drawings(copy)
        return drawings if drawings and all(kind(drawing) for drawing in drawings) else None

    def picture_drawings(self, node: Element) -> list[Element] | None:
        """The drawings of a w:drawing that holds only pictures or a w:pict that holds only VML
        pictures, or of an mc:AlternateContent whose chosen copy holds only such drawings (directly
        or in picture-only runs); None for anything else."""
        return self.drawings_of(node, picture_only)

    def shape_prose(self, node: Element) -> str | None:
        """The shape lines of a w:drawing or w:pict holding only shapes without text, or of an
        mc:AlternateContent whose chosen copy holds only such drawings, joined by a space in
        document order; None for anything else, which keeps its placeholder."""
        drawings = self.drawings_of(node, textless_shape)
        if drawings is None:
            return None
        return " ".join(shape_line(alt) for drawing in drawings for alt in shape_alts(drawing)) or None

    def picture_prose(self, node: Element, images: list[tuple[Element | None, dict[str, Any]]]) -> str | None:
        """The picture lines of a w:drawing that holds only pictures or a w:pict that holds only VML
        pictures, or of an mc:AlternateContent whose chosen copy holds only such drawings, joined by
        a space in document order; None for anything else, which keeps its placeholder. ``images``
        is what record_images returned for it.

        A picture is shown by its first image, the a:blip, not the SVG copy Word stores beside it.
        """
        drawings = self.picture_drawings(node)
        if drawings is None:
            return None
        first: dict[Element, dict[str, Any]] = {}
        for picture, entry in images:
            if picture is not None:
                first.setdefault(picture, entry)
        pictures = [picture for drawing in drawings for picture in picture_shapes(drawing)]
        if any(picture not in first for picture in pictures):
            return None  # a picture without an image reference: not one this can show
        return " ".join(picture_line(first[picture]) for picture in pictures)

    def object_nodes(self, node: Element) -> Iterator[Element]:
        """Outermost equations, w:sym, charts, diagrams, OLE objects, form controls, alt chunks and VML WordArt in ``node``, in document order.

        Like ``image_refs``: text box content is read when the box renders, only one
        copy of an mc:AlternateContent is read, and tracked deletions are skipped.
        """
        if node.tag == w("sym") and self.font_text(node) is not None:
            return  # text, like a w:t
        if node.tag in EQUATIONS or node.tag in {w("sym"), w("altChunk"), CHART, DIAGRAM, OLE_OBJECT, CONTROL}:
            yield node
            return
        if node.tag == TEXTPATH and normalize(node.get("string", "")):
            yield node  # WordArt; a v:textpath without text (e.g. in a v:shapetype) is only a style
            return
        if node.tag in {w("txbxContent"), w("del"), w("moveFrom")}:
            return
        if node.tag == f"{{{MC}}}AlternateContent":
            branch = self.image_branch(node)
            if branch is not None:
                yield from self.object_nodes(branch)
            return
        for child in node:
            yield from self.object_nodes(child)

    def record_objects(self, node: Element) -> None:
        """Fingerprint each object in ``node``: an equation by its accepted-view hash, a symbol by
        font and character, a chart, diagram, embedded object or imported chunk by its part, a
        form control by its activeX part (see control_fingerprint), and VML WordArt by its text."""
        if self.unselected:
            return
        for found in self.object_nodes(node):
            if found.tag == w("sym"):
                self.objects.append({"kind": "symbol", "part": self.part, "font": attr(found, "font"),
                                     "char": attr(found, "char").upper()})
            elif found.tag == CHART:
                self.objects.append(self.object_part("chart", found.get(f"{{{R}}}id")))
            elif found.tag == DIAGRAM:
                self.objects.append(self.object_part("diagram", found.get(f"{{{R}}}dm")))
            elif found.tag == OLE_OBJECT:
                entry = self.object_part("embedded object", found.get(f"{{{R}}}id"))
                entry["prog_id"] = found.get("ProgID", "")
                self.objects.append(entry)
            elif found.tag == CONTROL:
                self.objects.append(self.form_control(found.get(f"{{{R}}}id")))
            elif found.tag == w("altChunk"):
                self.objects.append(self.object_part("imported chunk", found.get(f"{{{R}}}id")))
            elif found.tag == TEXTPATH:
                self.objects.append({"kind": "WordArt", "part": self.part, "text": normalize(found.get("string", ""))})
            else:
                self.objects.append({"kind": "equation", "part": self.part, "sha256": equation_hash(found)})

    def object_part(self, kind: str, rid: str | None) -> dict[str, str | None]:
        """An object entry with the hash of the part ``rid`` points to, or its target if external.

        Part names are not recorded, so renaming a part with the same content is no change.
        """
        entry: dict[str, str | None] = {"kind": kind, "part": self.part}
        rel = self.rels.get(rid) if rid else None
        if rel is not None and rel[2]:
            entry["target"] = rel[1]  # never fetched, like linked images
        elif rel is not None and rel[1] in self.names and kind == "chart":
            entry["sha256"] = self.chart_fingerprint(rel[1])
        elif rel is not None and rel[1] in self.names:
            if rel[1] not in self.media:
                self.media[rel[1]] = self.hash_part(rel[1])
            entry["sha256"] = self.media[rel[1]][0]
        else:
            self.warn(MISSING_OBJECT_NOTE)
            entry["sha256"] = None
        return entry

    def form_control(self, rid: str | None) -> dict[str, str | None]:
        """A form control's object entry: its class ID as written and the fingerprint of the
        activeX part ``rid`` points to (see control_fingerprint), or its target if external.

        Part names are not recorded, so renumbering the activeX parts with the same content is no change.
        """
        self.warn(CONTROL_NOTE)
        entry: dict[str, str | None] = {"kind": "form control", "part": self.part, "class": None}
        rel = self.rels.get(rid) if rid else None
        if rel is not None and rel[2]:
            entry["target"] = rel[1]  # never fetched, like linked images
            return entry
        if rel is not None and rel[1] in self.names:
            self.control_parts.add(rel[1])
            entry["class"], entry["sha256"] = self.control_fingerprint(rel[1])
        else:
            entry["sha256"] = None
        if entry["sha256"] is None:
            self.warn(MISSING_OBJECT_NOTE)
        return entry

    def control_fingerprint(self, name: str) -> tuple[str | None, str | None]:
        """An activeX part's class ID (``ax:classid`` as written) and fingerprint.

        The fingerprint hashes the part's canonical form (tag, sorted attributes, stripped text and
        children, as JSON), with each relationship ID replaced by the SHA-256 of the part it points
        to (an external target by its target): so it covers the class ID, persistence and
        ``ax:ocxPr`` properties, and the bytes of the binary part that holds the control's state,
        but not part names. A part that cannot be parsed within the XML caps is hashed from its raw
        bytes. None when a relationship the part uses is missing or points to a missing part.
        """
        if name in self.control_hashes:
            return self.control_hashes[name]
        try:
            root = self.xml(name)
        except DocumentError:
            self.control_hashes[name] = None, self.hash_part(name)[0]
            return self.control_hashes[name]
        try:
            rels = self.relationships(name)
        except DocumentError:  # a relationship escaping the package: as if it were missing
            self.part_rels.pop(name, None)
            rels = {}
        missing = False

        def target(rid: str) -> str:
            nonlocal missing
            rel = rels.get(rid)
            if rel is not None and rel[2]:
                return "external:" + rel[1]
            if rel is None or rel[1] not in self.names:
                missing = True
                return ""
            self.control_parts.add(rel[1])
            if rel[1] not in self.media:
                self.media[rel[1]] = self.hash_part(rel[1])
            return self.media[rel[1]][0]

        def form(node: Element) -> list[Any]:
            attributes = sorted([key, target(value) if key.startswith(f"{{{R}}}") else value]
                                for key, value in node.attrib.items())
            return [node.tag, attributes, (node.text or "").strip(), [form(child) for child in node]]
        data = json.dumps(form(root), ensure_ascii=False, separators=(",", ":"))
        class_id = root.get(f"{{{ACTIVEX}}}classid")
        self.control_hashes[name] = class_id, None if missing else hashlib.sha256(data.encode("utf-8")).hexdigest()
        return self.control_hashes[name]

    def control_prose(self, node: Element, controls: list[Element]) -> str:
        """The [Form control] lines of a form_controls element, one per control, joined by a space;
        its VML is the controls' preview, so the parts that preview points to need not warn
        unless something else refers to them (see unclaimed_previews)."""
        if not self.unselected:
            self.control_wrappers.add(node)
            if self.root is not None:
                self.control_roots.setdefault(self.source, self.root)
            for item in node.iter():
                if item.tag == CONTROL:
                    continue
                for rid in relationship_ids(item):
                    rel = self.rels.get(rid)
                    if rel is not None and not rel[2]:
                        self.control_previews.add(rel[1])
        return " ".join([CONTROL_LINE] * len(controls))

    def unclaimed_previews(self) -> set[str]:
        """The parts form control previews point to that nothing else refers to: no other element
        of a story part holding a shown control, and no other part's relationships."""
        if not self.control_previews:
            return set()
        claimed: set[str] = set()
        for part, root in self.control_roots.items():
            rels = self.part_rels.get(part, {})
            stack = [root]
            while stack:
                node = stack.pop()
                if node in self.control_wrappers:
                    continue
                for rid in relationship_ids(node):
                    rel = rels.get(rid)
                    if rel is not None and not rel[2]:
                        claimed.add(rel[1])
                stack.extend(node)
        for name in self.names:
            if name not in self.control_roots and not name.endswith(".rels") and not name.endswith("/"):
                claimed.update(self.linked_parts(name))
        return self.control_previews - claimed

    def chart_tree(self, name: str) -> Element:
        """A chart part, parsed once within the XML caps for both its fingerprint and its [Chart] block."""
        if name not in self.chart_trees:
            self.chart_trees[name] = self.xml(name)
        return self.chart_trees[name]

    def chart_fingerprint(self, name: str) -> str:
        """A chart part's hash: of its canonical form (see ``chart_form``), or of its raw bytes
        when it cannot be parsed within the XML caps."""
        if name not in self.chart_hashes:
            try:
                self.chart_hashes[name] = chart_hash(self.chart_tree(name))
            except DocumentError:
                self.chart_hashes[name] = self.hash_part(name)[0]
        return self.chart_hashes[name]

    def equation_text(self, node: Element) -> str:
        """An equation as linear text: ``[Math: …]`` per m:oMath, separated by a space.

        It reads the accepted view, like the fingerprint: tracked deletions are left out,
        insertions kept, and formatting adds no text.
        """
        self.warn(MATH_NOTE)
        if node.tag == om("oMathPara"):
            maths = [normalize(self.math(child)) for child in math_children(node)] or [""]
        else:
            maths = [normalize(self.math(node))]
        return " ".join(f"[Math: {text or '(empty)'}]" for text in maths)

    def math(self, node: Element) -> str:
        """The linear text of one math element; arguments of structures are whitespace-normalised.

        Each level of nesting recurses straight into its children, so an equation can nest
        about as deeply as its fingerprint allows before failing.
        """
        tag = node.tag
        if tag in {om("t"), w("t")}:
            return re.sub(r"\s", " ", node.text or "")
        if tag in SPACES:
            return " "
        if tag == w("sym") and (char := self.font_text(node)) is not None:
            return re.sub(r"\s", " ", char)
        if tag == w("sym"):
            text = symbol_text(node)
            self.warn(SYMBOL_WARNING if text is None else SYMBOL_NOTE)
            return "[Unsupported sym]" if text is None else text
        if tag == f"{{{MC}}}AlternateContent":
            branch = self.image_branch(node)
            return "" if branch is None else "".join([self.math(child) for child in math_children(branch)])
        if tag == om("m"):
            rows = [", ".join([normalize(self.math(cell)) for cell in math_children(row) if cell.tag == om("e")])
                    for row in math_children(node) if row.tag == om("mr")]
            return "[" + "; ".join(rows) + "]"
        children = [(child, self.math(child)) for child in math_children(node)]
        if tag not in MATH_STRUCTURES:
            if tag.startswith(f"{{{M}}}") and tag not in MATH_CONTAINERS:
                self.warn(f"Unsupported math construct {tag.rsplit('}', 1)[-1]}; rendered as its text, structure not shown.")
            return "".join(text for _, text in children)
        args: MathArgs = {}
        for child, text in children:
            args.setdefault(child.tag.rsplit("}", 1)[-1], []).append((child, normalize(text)))
        if tag == om("f"):
            bar = "¦" if math_char(node, "type", "bar") == "noBar" else "/"
            return math_group(args, "num") + bar + math_group(args, "den")
        if tag in {om("sSup"), om("sSub"), om("sSubSup")}:
            return math_group(args, "e") + math_scripts(node, args)
        if tag == om("sPre"):
            return " ".join(part for part in (math_scripts(node, args), math_group(args, "e")) if part)
        if tag == om("rad"):
            degree = "" if math_flag(node, "degHide") else math_arg(args, "deg")
            return f"√({degree}&{math_arg(args, 'e')})" if degree else f"√({math_arg(args, 'e')})"
        if tag == om("d"):
            begin, separator, end = delimiters(node)
            return begin + separator.join(text for _, text in args.get("e", [])) + end
        if tag == om("nary"):
            scripts = math_scripts(node, args, hide=True)
            operand = math_arg(args, "e")
            return math_char(node, "chr", "∫") + scripts + (" " if scripts and operand else "") + operand
        if tag == om("func"):
            # The space already sets the operand apart: "sin x", "lim_(n→∞) a_n".
            return " ".join(part for part in (math_arg(args, "fName"), math_arg(args, "e")) if part)
        if tag in {om("limLow"), om("limUpp")}:
            limit = math_group(args, "lim")
            mark = "_" if tag == om("limLow") else "^"
            return math_group(args, "e") + (mark + limit if limit else "")
        if tag == om("acc"):
            return math_group(args, "e") + math_char(node, "chr", "\u0302")
        if tag == om("bar"):
            return math_group(args, "e") + ("\u0305" if math_char(node, "pos", "bot") == "top" else "\u0332")
        if tag == om("groupChr"):
            return math_group(args, "e") + math_char(node, "chr", "\u23df")
        if tag == om("eqArr"):
            return "; ".join(text for _, text in args.get("e", []))
        return math_arg(args, "e")  # m:box, m:borderBox, m:phant

    def open_field(self) -> OpenField | None:
        """The innermost field open in the story being read, if any."""
        return self.field_stack[-1] if len(self.field_stack) > self.field_base else None

    def hiding(self) -> bool:
        """Whether text read now is inside a field nested in another field's code, which Word
        never shows: only the outer field's result is visible."""
        field = self.open_field()
        return self.hidden_simple > 0 or (field is not None and field.hidden)

    def in_field_code(self) -> bool:
        """Whether a field beginning now is nested in another field's code, so its result is hidden."""
        field = self.open_field()
        return self.hiding() or (field is not None and field.code)

    def emit(self, text: str, anchored: str | None = None) -> str:
        """Return prose ``text`` and add it (or ``anchored``) to the story text comment ranges cover.

        Text inside a field nested in another field's code gives neither. Superscript text
        comes back between CITE_START and CITE_END, so a superscript citation after a full stop
        can end its sentence (prose.hold_citations), and each full stop in a run of an
        ordinal-dot language comes after ORDINAL_STOP (prose.ordinal_continues), or after
        TURKISH_STOP in Turkish (prose.turkish_continues); the story never gets the marks.
        """
        if self.hiding():
            return ""
        if not self.unselected:
            shown = text if anchored is None else anchored
            self.story.append(shown)
            if self.fragments and shown:
                # Field codes and results, note references, equations, picture lines and
                # placeholders record no formatting, and do not split a span around them.
                plain_text = self.unformatted or self.simple_fields or self.open_field() is not None
                self.fragments[-1].append((shown, *((UNFORMATTED, UNFORMATTED) if plain_text else self.run_kinds)))
        if self.run_stop_mark and not self.unformatted and "." in text:
            # A full stop in an ordinal-dot language may follow an ordinal ("am 3. Oktober"),
            # and in Turkish an abbreviation ("Kısıklı Cad. No: 12"), which does not end its
            # sentence (prose.ordinal_continues, prose.turkish_continues).
            text = text.replace(".", self.run_stop_mark + ".")
        if self.run_kinds[1] == "superscript" and not self.unformatted and text and "\n" not in text:
            # A field's result counts, as do tabs, symbols and whitespace, so a citation Word
            # splits into runs ("1,", " ", "2") is still one span; note references, equations,
            # pictures and line breaks do not.
            return CITE_START + text + CITE_END
        return text

    def unformatted_emit(self, text: str, anchored: str | None = None) -> str:
        """emit() text whose run formatting is not recorded: a note reference, an equation, a
        picture line or a placeholder."""
        self.unformatted += 1
        try:
            return self.emit(text, anchored)
        finally:
            self.unformatted -= 1

    def comment_marker(self, node: Element) -> None:
        """Track a comment range start/end or reference by its ID; the ID itself is not recorded."""
        if self.unselected:
            return
        comment = number_id(attr(node, "id"))
        if node.tag == w("commentReference"):
            self.comment_refs.setdefault(comment, self.part)
        elif node.tag == w("commentRangeStart"):
            self.open_ranges.setdefault(comment, len(self.story))
        else:
            start = self.open_ranges.pop(comment, None)
            if start is None:
                self.warn(UNCLOSED_COMMENT_NOTE)
            self.close_range(comment, start or 0)

    def close_range(self, comment: str, start: int) -> None:
        if self.ruby_closes is not None:
            self.ruby_closes.append((comment, start))
            return
        self.comment_ranges.setdefault(comment, (normalize("".join(self.story[start:])), self.part))

    def close_open_ranges(self) -> None:
        """Close the ranges still open at the end of a story at that end, with a warning."""
        if self.open_ranges:
            self.warn(UNCLOSED_COMMENT_NOTE)
            for comment, start in self.open_ranges.items():
                self.close_range(comment, start)
            self.open_ranges = {}

    def skip_markers(self, node: Element) -> None:
        """Track the comment markers in content that is not rendered, such as tracked deletions."""
        for descendant in node.iter():
            if descendant.tag in COMMENT_MARKERS:
                self.comment_marker(descendant)
            elif descendant.tag in NOTE_REFERENCES:
                self.unshown_notes.add(note_key(descendant))

    def anchor(self, node: Element) -> tuple[str, list[str]]:
        """Read ``node`` inline and render the text boxes, charts and diagrams it anchors as separate blocks."""
        text, boxes = self.anchor_boxes(node)
        return text, [self.anchored_block(box) for box in boxes]

    def anchor_boxes(self, node: Element) -> tuple[str, list[Element | str]]:
        """Read ``node`` inline and return the text boxes it anchors, not yet rendered, and its
        rendered [Chart] and [Diagram] blocks."""
        self.anchored.append([])
        text = self.inline(node)
        return text, self.anchored.pop()

    def anchored_block(self, item: Element | str) -> str:
        return item if isinstance(item, str) else self.text_box(item)

    def diagram(self, node: Element) -> str | None:
        """A SmartArt diagram's [Diagram] block, or None when its data part is missing, external,
        or holds no text-bearing points, so the drawing keeps its placeholder."""
        rid = node.get(f"{{{R}}}dm")
        rel = self.rels.get(rid) if rid else None
        if rel is None or rel[2] or rel[1] not in self.names:
            return None
        if rel[1] not in self.diagram_outlines:
            self.diagram_outlines[rel[1]] = self.diagram_outline(self.xml(rel[1]))
        lines = self.diagram_outlines[rel[1]]
        if lines is None:
            return None
        self.features["diagrams"] += 1
        self.warn(DIAGRAM_NOTE)
        return "\n\n".join(("[Diagram]", "\n".join(lines) or "(empty)", "[/Diagram]"))

    def diagram_outline(self, model: Element) -> list[str] | None:
        """The outline lines of a dgm:dataModel, or None when it has no text-bearing points.

        The parOf connections are walked depth-first from the doc point, siblings by srcOrd and
        then connection order, each point at most once, without recursion. Text-bearing points
        the walk never reaches follow at the top level, in point-list order, with a warning.
        """
        if model.tag != f"{{{DGM}}}dataModel":
            return None
        points: dict[str, tuple[str, str]] = {}  # modelId -> (type, text); the first point wins
        for point in model.findall(f"{{{DGM}}}ptLst/{{{DGM}}}pt"):
            points.setdefault(point.get("modelId", ""), (point.get("type", "node"), self.diagram_text(point)))
        bearing = [key for key, (kind, text) in points.items() if kind == "node" or (kind == "asst" and text)]
        if not bearing:
            return None
        children: dict[str, list[tuple[int, int, str]]] = {}
        for order, connection in enumerate(model.findall(f"{{{DGM}}}cxnLst/{{{DGM}}}cxn")):
            if connection.get("type", "parOf") != "parOf":
                continue
            rank = decimal(connection.get("srcOrd", "0"))
            children.setdefault(connection.get("srcId", ""), []).append(
                (rank if rank is not None else 0, order, connection.get("destId", "")))
        root = next((key for key, (kind, _) in points.items() if kind == "doc"), None)
        lines: list[str] = []
        visited: set[str] = set() if root is None else {root}
        # (point, level) pairs still to visit, the next one last.
        stack: list[tuple[str, int]] = [] if root is None else [
            (child, 0) for *_, child in sorted(children.get(root, []), reverse=True)]
        while stack:
            key, depth = stack.pop()
            if key in visited or key not in points:
                continue
            visited.add(key)
            self.diagram_line(lines, points[key], depth)
            stack.extend((child, depth + 1) for *_, child in sorted(children.get(key, []), reverse=True))
        unreached = [key for key in bearing if key not in visited]
        if any(points[key][1] for key in unreached):
            self.warn(DIAGRAM_UNREACHED_NOTE)
        for key in unreached:
            self.diagram_line(lines, points[key], 0)
        return lines

    def diagram_line(self, lines: list[str], point: tuple[str, str], depth: int) -> None:
        """Add a point's outline line, split into sentences like a list item; empty points add none."""
        kind, text = point
        found = sentences(text) if kind in {"node", "asst"} else []
        if found:
            indent = "  " * min(MAX_DIAGRAM_INDENT, depth)
            lines.append(indent + "- " + ("\n" + indent + "  ").join(found))

    def diagram_text(self, point: Element) -> str:
        """A point's text: each dgm:t paragraph's runs, fields and breaks, normalised, joined by a space."""
        return drawing_text(point.findall(f"{{{DGM}}}t/{{{A}}}p"))

    def chart(self, node: Element) -> str | None:
        """A chart's [Chart] block, or None when its part is missing, external, or holds no
        labels, so the drawing keeps its placeholder."""
        rid = node.get(f"{{{R}}}id")
        rel = self.rels.get(rid) if rid else None
        if rel is None or rel[2] or rel[1] not in self.names:
            return None
        if rel[1] not in self.chart_labels:
            self.chart_labels[rel[1]] = self.chart_lines(self.chart_tree(rel[1]))
        lines = self.chart_labels[rel[1]]
        if not lines:
            return None
        self.features["charts"] += 1
        self.warn(CHART_NOTE)
        return "\n\n".join(("[Chart]", "\n".join(lines), "[/Chart]"))

    def chart_lines(self, space: Element) -> list[str]:
        """A chart part's label lines: the title, axis titles in document order, then series
        names in document order with their string categories, at most MAX_CHART_CATEGORIES.

        Categories every series shares are listed once after the series; otherwise each
        series's categories follow its name.
        """
        chart = space.find(ch("chart")) if space.tag == ch("chartSpace") else None
        if chart is None:
            return []
        lines = []
        title = chart.find(ch("title"))
        # Word's automatic title is never inferred, so c:autoTitleDeleted has nothing to hide:
        # Office ignores it when c:title is present (MS-OI29500, Part 1 §21.2.2.7).
        if title is not None and (text := chart_text(title.find(ch("tx")))):
            lines.append(f"Title: {text}")
        plot = chart.find(ch("plotArea"))
        if plot is None:
            return lines
        for axis in plot:
            heading = axis.find(ch("title")) if axis.tag in CHART_AXES else None
            if heading is not None and (text := chart_text(heading.find(ch("tx")))):
                lines.append(f"Axis title: {text}")
        # Every chart-type group (c:barChart, c:lineChart, c:pieChart, ...) holds its series.
        series = [(chart_text(ser.find(ch("tx"))), chart_categories(ser.find(ch("cat"))))
                  for group in plot if group.tag.startswith(f"{{{CHART_NS}}}") and group.tag.endswith("Chart")
                  for ser in group.findall(ch("ser"))]
        lists = [categories for _, categories in series if categories]
        shared = all(categories == lists[0] for categories in lists)
        labels: list[tuple[str, str]] = []  # (kind, text)
        for name, categories in series:
            if name:
                labels.append(("Series", name))
            if not shared:
                labels.extend(("Category", category) for category in categories)
        if shared and lists:
            labels.extend(("Category", category) for category in lists[0])
        counted = 0
        hidden = sum(kind == "Category" for kind, _ in labels) - MAX_CHART_CATEGORIES
        for kind, text in labels:
            if kind == "Category":
                counted += 1
                if counted == MAX_CHART_CATEGORIES + 1:
                    lines.append(f"Category: … ({hidden} more)")
                if counted > MAX_CHART_CATEGORIES:
                    continue
            lines.append(f"{kind}: {text}")
        return lines

    def text_box(self, box: Element) -> str:
        self.features["text boxes"] += 1
        self.warn(TEXT_BOX_NOTE)
        # A text box is its own story: a range open around its anchor does not cover its
        # text, and a range inside it runs at most to the box's edges.
        # Fields still open around its anchor do not hide its own fields either.
        outer = self.story, self.open_ranges, self.ruby_closes
        fields = self.field_base, self.hidden_simple
        self.story, self.open_ranges, self.ruby_closes = [], {}, None
        self.field_base, self.hidden_simple = len(self.field_stack), 0
        try:
            value = self.blocks(box)
            self.close_open_ranges()
            self.close_fields_from(self.field_base)
        finally:
            self.story, self.open_ranges, self.ruby_closes = outer
            self.field_base, self.hidden_simple = fields
        return "\n\n".join(("[Text box]", value or "(empty)", "[/Text box]"))

    def hidden_text_box(self, box: Element) -> None:
        """Read a text box inside a hidden field, which shows nothing, for its metadata: its
        fields, images and objects are recorded as in any text box."""
        outer = self.story, self.open_ranges, self.ruby_closes, self.block_items
        base = len(self.field_stack)
        self.story, self.open_ranges, self.ruby_closes = [], {}, None
        try:
            self.blocks(box)
            self.close_open_ranges()
            self.close_fields_from(base)
        finally:
            self.story, self.open_ranges, self.ruby_closes, self.block_items = outer

    def inline(self, node: Element) -> str:
        tag = node.tag
        local = tag.rsplit("}", 1)[-1]
        if tag in {w("del"), w("ins"), w("moveFrom"), w("moveTo")}:
            self.review.append({"kind": local, "author": attr(node, "author"),
                                "text": self.raw_text(node), "part": self.part})
            if local in {"del", "moveFrom"}:
                self.skip_markers(node)
                return ""
        if tag in COMMENT_MARKERS:
            self.comment_marker(node)
            return ""
        if tag == w("r"):
            outer_kinds, outer_mark = self.run_kinds, self.run_stop_mark
            self.run_kinds, self.run_stop_mark = self.run_formatting(node)
            try:
                return "".join(self.inline(child) for child in node)
            finally:
                self.run_kinds, self.run_stop_mark = outer_kinds, outer_mark
        if tag == w("p"):
            outer_style, self.paragraph_style = self.paragraph_style, self.paragraph_style_id(node)
            try:
                return "".join(self.inline(child) for child in node)
            finally:
                self.paragraph_style = outer_style
        if tag == w("t"):
            # XML source line wrapping is whitespace, unlike Word's explicit w:br.
            return self.emit(re.sub(r"\s", " ", node.text or ""))
        if tag == w("delText"):
            return ""
        if tag in {w("br"), w("cr")}:
            return self.emit("\n", " ")
        if tag in {w("tab"), w("ptab")}:
            return self.emit(" ")
        if tag == w("ruby"):
            return self.ruby(node)
        if tag == w("noBreakHyphen"):
            return self.emit("\u2011")
        if tag == w("softHyphen"):
            return self.emit("\u00ad")
        if tag in NOTE_REFERENCES:
            return self.note_reference(node)
        if tag == w("hyperlink"):
            rid = node.get(f"{{{R}}}id")
            rel = self.rels.get(rid)
            target = rel[1] if rel else "#" + attr(node, "anchor")
            if rid and not rel:
                self.warn("Some hyperlink relationships are missing; destinations may be incomplete.")
            visible = "".join(self.inline(child) for child in node)
            self.record_link(target, visible)
            return visible
        if tag == w("fldChar"):
            kind = attr(node, "fldCharType")
            state = ""
            if kind == "begin":
                data = node.find("w:ffData", NS)
                form = None if data is None else self.form_field(data)
                self.field_stack.append(OpenField([], form, self.in_field_code(),
                                                  locked=on_off(attr(node, "fldLock"))))
                state = self.form_state(form)
            elif kind == "separate" and self.field_stack:
                field = self.field_stack[-1]
                field.code = False
                field.result = len(self.story)
                if (token := volatile_token("".join(field.instruction), field.locked)) is not None:
                    # The token stands for the result, which is hidden up to the field's end.
                    state = self.volatile(token)
                    field.hidden = field.volatile = True
            elif kind == "end" and self.field_stack:
                self.close_field()
            self.warn("Fields use saved display text, which can be stale; codes are fingerprinted, not evaluated (including Zotero).")
            return state
        if tag == w("instrText"):
            if self.field_stack:
                self.field_stack[-1].instruction.append(node.text or "")
            else:
                self.record_field(node.text or "")
            return ""
        if tag == w("fldSimple"):
            instruction = attr(node, "instr")
            self.record_field(instruction)
            self.warn("Fields use saved display text, which can be stale; codes are fingerprinted, not evaluated (including Zotero).")
            token = volatile_token(instruction, on_off(attr(node, "fldLock")))
            self.simple_fields += 1
            try:
                if self.in_field_code() or token is not None:
                    shown = "" if token is None or self.in_field_code() else self.volatile(token)
                    volatile = int(token is not None)
                    self.hidden_simple += 1
                    self.volatile_simple += volatile
                    try:
                        value = shown + "".join(self.inline(child) for child in node)
                    finally:
                        self.hidden_simple -= 1
                        self.volatile_simple -= volatile
                else:
                    value = "".join(self.inline(child) for child in node)
            finally:
                self.simple_fields -= 1
            if (link_target := hyperlink_target(instruction)) is not None:
                self.record_link(link_target, value)
            return value
        if tag == f"{{{MC}}}AlternateContent" and (branch := self.branch(node)) is not None:
            return "".join(self.inline(child) for child in branch)
        if tag == w("sym") and (char := self.font_text(node)) is not None:
            # Text written one character at a time in an ordinary font reads as its w:t would.
            return self.emit(re.sub(r"\s", " ", char))
        if empty_pict(node):
            return ""  # Word shows nothing for it
        if tag in EQUATIONS:
            self.record_objects(node)
            # Marked, so sentence splitting never breaks inside it; comment anchors get it unmarked.
            text = self.equation_text(node)
            return self.unformatted_emit(MATH_START + text + MATH_END, text)
        controls = form_controls(node) if tag in CONTROL_WRAPPERS else []
        # A form control's preview picture is part of the control, not an image of its own.
        images = (self.record_images(node) if tag in {w("drawing"), w("pict"), f"{{{MC}}}AlternateContent"}
                  and not controls else [])
        if tag in {w("drawing"), w("pict"), w("object"), w("altChunk"), f"{{{MC}}}AlternateContent", w("sym")}:
            self.record_objects(node)
        if controls:
            # Marked like a picture line; its markup is not audited (see audit), so the note covers it.
            text = self.control_prose(node, controls)
            return self.unformatted_emit(MATH_START + text + MATH_END, text)
        if tag == w("sym") and (char := symbol_text(node)) is not None:
            if not self.hiding():
                self.warn(SYMBOL_NOTE)
            return self.emit(char)
        # Text boxes, charts and diagrams in a hidden field are not shown, like its other text;
        # they keep their placeholder warnings, and the boxes are still read for their metadata.
        hidden = self.hiding()
        if hidden and tag in {w("drawing"), w("pict"), w("txbxContent")}:
            for box in self.text_boxes(node):
                self.hidden_text_box(box)
        anchoring = bool(self.anchored) and not hidden
        if tag in {w("drawing"), w("pict"), w("txbxContent")} and anchoring and (boxes := self.text_boxes(node)):
            self.anchored[-1].extend(boxes)
            if not self.unrendered_shape_parts(node, self.anchor_objects(node)):
                return ""
        elif (tag in {w("drawing"), w("pict"), f"{{{MC}}}AlternateContent"} and anchoring
              and (rendered := self.anchor_objects(node)) and not self.unrendered_shape_parts(node, rendered)):
            return ""
        if local in {"drawing", "pict", "AlternateContent"} and (pictures := self.picture_prose(node, images)) is not None:
            # Marked, like an equation, so sentence splitting never breaks a picture line.
            return self.unformatted_emit(MATH_START + pictures + MATH_END, pictures)
        if local in {"drawing", "pict", "AlternateContent"} and (shapes := self.shape_prose(node)) is not None:
            # Marked like a picture line; its markup is not audited (see audit), so the note covers it.
            if not self.hiding():
                self.warn(SHAPE_NOTE)
            return self.unformatted_emit(MATH_START + shapes + MATH_END, shapes)
        if local in {"drawing", "pict", "object", "txbxContent", "AlternateContent", "altChunk", "sym"}:
            self.warn(f"Unsupported {local}: content is not rendered in prose; inspect the DOCX in Word.")
            self.features[local] += 1
            return self.unformatted_emit(f"[Unsupported {local}]")
        if tag in {w("pPr"), w("rPr"), w("sdtPr"), w("sdtEndPr")}:
            return ""
        return "".join(self.inline(child) for child in node)

    def volatile(self, token: str) -> str:
        """Prose for a volatile field's result: its token, with the coverage note when it shows.

        An empty token (a SEQ field with \\h) shows nothing and adds no note."""
        if not token:
            return ""
        if not self.hiding() and not self.unselected:
            self.warn(FIELD_TOKEN_NOTES.get(token, VOLATILE_FIELD_NOTE))
        return self.emit(token)

    def note_reference(self, node: Element) -> str:
        """A footnote or endnote reference's marker, without its ID, which Word and LibreOffice
        renumber on save; the first reference to a note also anchors the note's block."""
        key = note_key(node)
        kind = key[0]
        self.features[kind + " references"] += 1
        if self.hiding():
            self.unshown_notes.add(key)
            return ""
        if key not in self.notes:
            if kind in self.note_kinds:
                self.warn(MISSING_NOTE_NOTE)
        elif self.anchored and not self.in_note and key not in self.note_refs:
            self.note_refs[key] = len(self.note_refs)
            self.anchored[-1].append(f"\x00{self.note_refs[key]}\x00")
        return self.unformatted_emit(f"[^{kind}]")

    def ruby(self, node: Element) -> str:
        """Ruby as read: the base text, then its phonetic guide in parentheses (see with_guide);
        w:rubyPr is formatting.

        The guide (w:rt) is stored first and read first, so comment markers inside the ruby keep
        their order; its story text is then moved behind the base's. A comment marker inside the
        ruby counts as at the ruby's edge: a range starting or ending inside it covers all of it.
        """
        base_children, guide_children = ruby_parts(node)
        start = len(self.story)
        fragments = self.fragments[-1] if self.fragments else []
        fragment_start = len(fragments)
        outer, self.ruby_closes = self.ruby_closes, []
        try:
            guide = "".join(self.inline(child) for child in guide_children)
            middle, fragment_middle = len(self.story), len(fragments)
            base = "".join(self.inline(child) for child in base_children)
        finally:
            closes, self.ruby_closes = self.ruby_closes, outer
        shown = bool(plain_text(guide).strip())
        if not self.unselected:
            guide_story, base_story = self.story[start:middle], self.story[middle:]
            self.story[start:] = base_story + (["(", *guide_story, ")"] if shown else [])
            # The paragraph's fragments, in the same reading order.
            guide_parts, base_parts = fragments[fragment_start:fragment_middle], fragments[fragment_middle:]
            fragments[fragment_start:] = base_parts + ([("(", None, None), *guide_parts, (")", None, None)]
                                                       if shown else [])
        for comment, at in self.open_ranges.items():
            if at > start:  # opened inside the ruby
                self.open_ranges[comment] = start
        for comment, at in closes or ():
            self.close_range(comment, min(at, start))
        return with_guide(base, guide)

    def anchor_objects(self, node: Element) -> frozenset[Element]:
        """Render the charts and SmartArt diagrams in a drawing as anchored blocks, in document
        order; return those that rendered.

        They are found as objects are, so those in text boxes render with the box, and none
        render from an unselected mc:AlternateContent copy.
        """
        if self.unselected:
            return frozenset()
        rendered = []
        for found in self.object_nodes(node):
            block = self.chart(found) if found.tag == CHART else self.diagram(found) if found.tag == DIAGRAM else None
            if block is not None:
                self.anchored[-1].append(block)
                rendered.append(found)
        return frozenset(rendered)

    def close_field(self) -> None:
        field = self.field_stack.pop()
        instruction = "".join(field.instruction)
        self.record_field(instruction, field.form)
        if (target := hyperlink_target(instruction)) is not None:
            # The result as prose shows it: the story text since its separate; nothing when hidden.
            shown = "" if field.result is None or field.hidden else "".join(self.story[field.result:])
            self.record_link(target, shown)

    def record_link(self, target: str, shown: str) -> None:
        self.links.append({"text": normalize(plain(shown)), "target": target, "part": self.part})

    def record_field(self, instruction: str, form: dict[str, Any] | None = None) -> None:
        value = normalize(instruction)
        entry: dict[str, Any] = {"command": field_command(value),
                                 "sha256": hashlib.sha256(field_fingerprint(value).encode()).hexdigest(),
                                 "part": self.part}
        if form is not None:
            # Only for checkbox and dropdown form fields, so other fields keep their metadata.
            entry["form"] = form
            self.warn(FORM_FIELD_NOTE)
        self.fields.append(entry)

    def form_state(self, form: dict[str, Any] | None) -> str:
        """The prose for a legacy checkbox or dropdown form field, where its field begins.

        Word writes no display text for these fields, so their recorded state is the prose:
        a checkbox reads as Word's content-control glyphs, a dropdown as its selected entry
        (nothing when none is selected). None render from an unselected mc:AlternateContent
        copy, whose prose is read alongside the chosen copy's.
        """
        if form is None or self.unselected:
            return ""
        if form["type"] == "checkbox":
            return self.emit(CHECKED if form["checked"] else UNCHECKED)
        return self.emit(form["selected"] or "")

    def form_field(self, data: Element) -> dict[str, Any] | None:
        """The state of a legacy checkbox or dropdown form field from its w:ffData, else None.

        A text input's visible value is already prose, so it records nothing here. The field's
        name (w:name) is left out: it is invisible, Word generates it, and LibreOffice renames
        unnamed and duplicate fields ("Bookmark", "Check1 Copy 1") on every save.
        """
        box = data.find("w:checkBox", NS)
        if box is not None:
            # The current state, else the default state; an absent w:val is on, as for any ST_OnOff.
            state = box.find("w:checked", NS)
            if state is None:
                state = box.find("w:default", NS)
            return {"type": "checkbox", "checked": state is not None and on_off(attr(state, "val", "1"))}
        dropdown = data.find("w:ddList", NS)
        if dropdown is None:
            return None
        entries = [attr(entry, "val") for entry in dropdown.findall("w:listEntry", NS)]
        # w:result is the zero-based selected entry; without one, w:default applies, which defaults to 0.
        chosen = dropdown.find("w:result", NS)
        if chosen is None:
            chosen = dropdown.find("w:default", NS)
        index = 0 if chosen is None else decimal(attr(chosen, "val"))
        # An index that names no entry is recorded as null, never guessed.
        selected = entries[index] if index is not None and 0 <= index < len(entries) else None
        return {"type": "dropdown", "entries": entries, "selected": selected}

    def paragraph_style_id(self, paragraph: Element) -> str:
        """The paragraph style a w:p applies: its w:pStyle, else (or when no such style exists,
        as Word reads it) the default paragraph style."""
        style = paragraph.find("w:pPr/w:pStyle", NS)
        style_id = attr(style, "val") if style is not None else ""
        return style_id if style_id and style_id in self.styles else self.default_styles.get("paragraph", "")

    def style_run(self, style_id: str) -> dict[str, Any]:
        """A style's run properties through its w:basedOn chain: "strike" is whether the styles
        in the chain that turn strike on toggle it on (an odd number of them), as for any toggle
        property; double strike (bool), w:vertAlign (str) and the language ("lang", str) come
        from the nearest style that sets them, and are absent when none does."""
        if style_id in self.style_runs:
            return self.style_runs[style_id]
        found: dict[str, Any] = {}
        strike = False
        seen = set()
        current = style_id
        while current and current in self.styles and current not in seen:
            seen.add(current)
            style = self.styles[current]
            own = run_properties(style.find("w:rPr", NS))
            strike ^= bool(own.pop("strike", False))
            found = {**own, **found}
            based = style.find("w:basedOn", NS)
            current = attr(based, "val") if based is not None else ""
        found["strike"] = strike
        self.style_runs[style_id] = found
        return found

    def default_run(self) -> dict[str, Any]:
        """The run properties w:docDefaults sets (run_properties), read once."""
        if self.default_run_properties is None:
            self.default_run_properties = run_properties(self.run_defaults)
        return self.default_run_properties

    def run_formatting(self, run: Element) -> tuple[tuple[str | None, str | None], str]:
        """A run's effective (strike kind, vertical kind), as recorded in metadata["formatting"],
        and the mark its full stops get from its language (w:lang/@w:val): ORDINAL_STOP for an
        ordinal-dot language (prose.ORDINAL_LANGUAGES), TURKISH_STOP for Turkish, which is one, and
        "" for any other.

        Direct formatting (w:rPr) wins, then the character style chain, the paragraph style chain
        and w:docDefaults. Strike is a toggle property (ECMA-376 17.7.3): direct formatting sets
        its state, while each style level that turns it on (w:docDefaults, each style of the
        paragraph and character style chains) toggles the state, so a strike in both the
        paragraph and the character style, or in a style and the style it is based on, cancels
        out. Double strike is not a toggle property, so the nearest setting wins, as for
        w:vertAlign and the language ("x-none" names none). Table styles are not read.
        """
        direct = run.find("w:rPr", NS)
        own = run_properties(direct)
        style = direct.find("w:rStyle", NS) if direct is not None else None
        style_id = attr(style, "val") if style is not None else ""
        character = self.style_run(style_id if style_id and style_id in self.styles
                                   else self.default_styles.get("character", ""))
        paragraph = self.style_run(self.paragraph_style)
        defaults = self.default_run()
        layers = (own, character, paragraph, defaults)
        double = next((layer["dstrike"] for layer in layers if "dstrike" in layer), False)
        single = own["strike"] if "strike" in own else (
            bool(defaults.get("strike")) ^ paragraph["strike"] ^ character["strike"])
        strike = "double strikethrough" if double else "strikethrough" if single else None
        vertical = next((layer["vertAlign"] for layer in layers if "vertAlign" in layer), "")
        language = next((layer["lang"] for layer in layers if "lang" in layer), "")
        mark = "" if not ordinal_language(language) else TURKISH_STOP if turkish_language(language) else ORDINAL_STOP
        return (strike, VERTICAL.get(vertical)), mark

    def properties(self, paragraph: Element) -> tuple[list[Element], str]:
        direct = paragraph.find("w:pPr", NS)
        style = direct.find("w:pStyle", NS) if direct is not None else None
        style_id = attr(style, "val") if style is not None else ""
        properties = []
        if direct is not None:
            properties.append(direct)
        seen = set()
        while style_id in self.styles and style_id not in seen:
            seen.add(style_id)
            current = self.styles[style_id]
            prop = current.find("w:pPr", NS)
            if prop is not None:
                properties.append(prop)
            based = current.find("w:basedOn", NS)
            style_id = attr(based, "val") if based is not None else ""
        return properties, attr(style, "val") if style is not None else ""

    def paragraph(self, nodes: list[Element]) -> str:
        """One paragraph as Word's accepted view shows it.

        ``nodes`` is a w:p, or a chain of them whose marks but the last's are tracked
        deletions or drop caps (see joined_paragraph), with any markers between them. A chain reads as
        one paragraph: its text joined with nothing in between, as Word joins it, then the
        blocks each paragraph anchors, in order. The last paragraph keeps its mark, so its
        properties decide the heading or list rendering.
        """
        texts: list[str] = []
        boxes: list[Element | str] = []
        outer = self.run_kinds, self.run_stop_mark, self.paragraph_style
        self.run_kinds, self.run_stop_mark = (None, None), ""
        self.fragments.append([])
        try:
            for node in nodes:
                if node.tag == w("p"):
                    text, anchored = self.anchor_boxes(node)
                    texts.append(text)
                    boxes.extend(anchored)
                elif node.tag in COMMENT_MARKERS:
                    self.comment_marker(node)
        finally:
            fragments = self.fragments.pop()
            self.run_kinds, self.run_stop_mark, self.paragraph_style = outer
        self.record_formatting(fragments)
        self.emit("", " ")  # a paragraph boundary is a space in comment anchors; a joined one is nothing
        # Render the paragraph before its boxes so list first use follows prose order.
        own = self.paragraph_text(nodes[-1], "".join(texts))
        return "\n\n".join(part for part in (own, *(self.anchored_block(box) for box in boxes)) if part)

    def record_formatting(self, fragments: list[tuple[str, str | None, str | None]]) -> None:
        """Record a paragraph's strikethrough, superscript and subscript spans, in reading order.

        Neighbouring fragments of one kind are one span however the runs are split; strike and
        vertical alignment are spanned independently. A span keeps up to FORMATTING_CONTEXT
        characters of the paragraph's text before it, from a word boundary, as its context.
        UNFORMATTED fragments are left out of both.
        """
        if not any(strike or vertical for _, strike, vertical in fragments):
            return
        fragments = [fragment for fragment in fragments if fragment[1] != UNFORMATTED]
        text = "".join(piece for piece, _, _ in fragments)
        for start, stop, _, kind in sorted(formatted_spans(fragments)):
            span = text[start:stop]
            if not span.strip():
                continue
            before = normalize(text[:start + len(span) - len(span.lstrip())])
            if len(before) > FORMATTING_CONTEXT:
                cut = before[-FORMATTING_CONTEXT:]
                if before[-FORMATTING_CONTEXT - 1] != " " and " " in cut:
                    cut = cut[cut.index(" ") + 1:]
                before = cut.strip()
            self.formatting.append({"kind": kind, "text": normalize(span), "part": self.part, "before": before})

    def paragraph_text(self, node: Element, text: str) -> str:
        if "\n" in text:
            self.block_items += 1
        lines = math_sentences(text)
        if not lines:
            return ""
        props, style_id = self.properties(node)
        outline = next((p.find("w:outlineLvl", NS) for p in props
                        if p.find("w:outlineLvl", NS) is not None), None)
        heading = re.fullmatch(r"Heading([1-9])", style_id, flags=re.I)
        if outline is not None and attr(outline, "val").isdigit() and int(attr(outline, "val")) < 9:
            level = min(6, int(attr(outline, "val")) + 1)
        else:
            level = min(6, int(heading[1])) if heading else 0
        num = next((p.find("w:numPr", NS) for p in props if p.find("w:numPr", NS) is not None), None)
        if level:
            return "#" * level + " " + normalize(plain(text))
        if num is not None:
            # Prose keeps the rule it had before list metadata: the nearest numPr alone decides
            # whether this is a list item and how far it is indented. The inherited numId and
            # the style-associated level are resolved for the metadata only.
            num_id = num.find("w:numId", NS)
            if num_id is None or attr(num_id, "val") != "0":
                self.warn(LIST_NOTE)
                recorded = self.record_list(props, num, self.numbering_level(node, props, num, style_id))
                ilvl = num.find("w:ilvl", NS)
                depth = attr(ilvl, "val", "0") if ilvl is not None else "0"
                indent = "  " * min(20, int(depth)) if depth.isdigit() else ""
                self.block_items += 1
                # The marker shows only the kind of list, never a counter, so inserting an item
                # changes no other line.
                marker = "1. " if recorded is not None and numbered(recorded) else "- "
                return indent + marker + ("\n" + indent + " " * len(marker)).join(lines)
        return "\n".join(lines)

    def list_id(self, props: list[Element], num: Element) -> str | None:
        """The nearest numId, including one inherited by a partial direct numPr."""
        # A numPr may carry only ilvl and inherit numId from its style chain.
        found = num.find("w:numId", NS)
        if found is None:
            found = next((n for p in props if (n := p.find("w:numPr/w:numId", NS)) is not None), None)
        return number_id(attr(found, "val")) if found is not None else None

    def numbering_level(self, paragraph: Element, props: list[Element], num: Element, style_id: str) -> int:
        """The level whose format is recorded: direct ilvl, else the level associated with the style."""
        ilvl = paragraph.find("w:pPr/w:numPr/w:ilvl", NS)
        if ilvl is None:
            num_id = self.list_id(props, num)
            definition = self.nums.get(num_id) if num_id is not None else None
            abstract_id = definition.find("w:abstractNumId", NS) if definition is not None else None
            abstract = None if abstract_id is None else self.abstract_nums.get(number_id(attr(abstract_id, "val")))
            levels = {} if definition is None or abstract is None else self.effective_levels(definition, abstract)
            seen = set()
            # A derived paragraph style may inherit its numbering from a basedOn style.
            # Match the nearest style first, independent of numbering-level XML order.
            while levels and style_id in self.styles and style_id not in seen:
                seen.add(style_id)
                for number, lvl in levels.items():
                    associated = lvl.find("w:pStyle", NS)
                    if associated is not None and attr(associated, "val") == style_id:
                        return number
                based = self.styles[style_id].find("w:basedOn", NS)
                style_id = attr(based, "val") if based is not None else ""
            ilvl = num.find("w:ilvl", NS)
        level = decimal(attr(ilvl, "val")) if ilvl is not None else None
        return level if level is not None and level >= 0 else 0

    def effective_levels(self, num: Element, abstract: Element) -> dict[int, Element]:
        """Each level's w:lvl once w:lvlOverride is applied, abstract levels first in document order."""
        levels: dict[int, Element] = {}
        for lvl in abstract.findall("w:lvl", NS):
            number = decimal(attr(lvl, "ilvl"))
            if number is not None and number >= 0:
                levels.setdefault(number, lvl)
        overridden = set()
        for override in num.findall("w:lvlOverride", NS):
            number = decimal(attr(override, "ilvl"))
            if number is None or number < 0 or number in overridden:
                continue  # the first override of a level is the one that applies
            overridden.add(number)
            replacement = override.find("w:lvl", NS)
            if replacement is not None:  # replaces the whole level, style association included
                levels[number] = replacement
        return levels

    def record_list(self, props: list[Element], num: Element, level: int) -> dict[str, Any] | None:
        """Fingerprint the effective format of one used list level, keyed by first use.

        Returns the level's recorded format, or None when a style switches numbering off.
        """
        num_id = self.list_id(props, num)
        if num_id == "0":
            return None  # numbering switched off by a style; nothing to fingerprint
        found = self.level_formats.get((num_id, level))
        if found is None:
            found = self.level_formats[(num_id, level)] = self.list_level(num_id, level)
        key = self.list_instance(num_id, level, found)
        entry = self.lists.setdefault(key, {"list": len(self.lists) + 1, "part": self.part, "levels": {}})
        if level not in entry["levels"]:
            entry["levels"][level] = found
        # The level is part of a run: items of one list can take different formats from their levels
        # without any difference in prose, when the level comes from the paragraph style.
        run = {"list": entry["list"], "part": self.part, "level": level}
        last = self.list_runs[-1] if self.list_runs else None
        if last is not None and all(last[key] == value for key, value in run.items()):
            last["items"] += 1
        else:
            self.list_runs.append({**run, "items": 1})
        recorded: dict[str, Any] = entry["levels"][level]
        return recorded

    def list_instance(self, num_id: str | None, level: int, found: dict[str, Any]) -> str:
        """The numbering instance an item of ``num_id`` at ``level`` counts in, as a ``lists`` key.

        Word keeps one count per w:abstractNum, so items of different w:num on one abstract
        numbering continue each other's count. A w:num with w:lvlOverride entries (startOverride
        or replacement w:lvl) restarts its abstract numbering once, the first time it is used at an
        overridden level; every other item (including later uses of that w:num and uses at
        non-overridden levels before any override applies) counts in its abstract numbering's
        current instance. So the items LibreOffice splits from one w:num into two on save, the
        second without the first's startOverride, stay one list. An item whose level format differs
        from the one its instance recorded starts a new instance instead, so the change is not
        hidden. A w:num without a resolvable definition is its own list, as before.
        """
        name = num_id or ""
        if name not in self.num_abstracts:
            definition = self.nums.get(num_id) if num_id is not None else None
            reference = definition.find("w:abstractNumId", NS) if definition is not None else None
            abstract_id = None if reference is None else number_id(attr(reference, "val"))
            abstract = None if abstract_id is None else self.abstract_nums.get(abstract_id)
            if definition is None or abstract is None or abstract.find("w:numStyleLink", NS) is not None:
                abstract_id = None
            self.num_abstracts[name] = abstract_id
            self.num_overrides[name] = override_levels(definition) if definition is not None else set()
        abstract_id = self.num_abstracts[name]
        if abstract_id is None:
            return "num:" + name  # an unresolvable definition: one list per numId, as before
        overrides = self.num_overrides[name]
        restarting = level in overrides
        if restarting:
            overrides.clear()
        key = None if restarting else self.abstract_instances.get(abstract_id)
        held = self.lists[key]["levels"].get(level) if key is not None else None
        if key is None or (held is not None and (held["format"], held["text"]) != (found["format"], found["text"])):
            key = self.abstract_instances[abstract_id] = f"instance:{len(self.lists)}"
        return key

    def list_level(self, num_id: str | None, level: int) -> dict[str, Any]:
        """Resolve w:num -> w:abstractNum -> w:lvl, applying w:lvlOverride."""
        unknown = {"level": level, "format": "unknown", "text": "", "start": 0}
        num = self.nums.get(num_id) if num_id is not None else None
        abstract_id = num.find("w:abstractNumId", NS) if num is not None else None
        abstract = None if abstract_id is None else self.abstract_nums.get(number_id(attr(abstract_id, "val")))
        if num is None or abstract is None or abstract.find("w:numStyleLink", NS) is not None:
            self.warn(UNKNOWN_LIST_NOTE)
            return unknown
        override = next((o for o in num.findall("w:lvlOverride", NS) if decimal(attr(o, "ilvl")) == level), None)
        lvl = self.effective_levels(num, abstract).get(level)
        if lvl is None:
            self.warn(UNKNOWN_LIST_NOTE)
            return unknown
        fmt = lvl.find("w:numFmt", NS)
        alternate = lvl.find(f"{{{MC}}}AlternateContent")
        if fmt is None and alternate is not None:
            # Word stores custom formats such as "001, 002, ..." in mc:Choice, with a Fallback.
            fmt = next((f for branch in alternate for f in branch.findall("w:numFmt", NS)), None)
        # OOXML defaults an absent w:numFmt to decimal.
        format_name = attr(fmt, "val", "decimal") if fmt is not None else "decimal"
        if fmt is not None and attr(fmt, "format"):
            format_name += ": " + attr(fmt, "format")
        text = lvl.find("w:lvlText", NS)
        start = lvl.find("w:start", NS)
        start_override = override.find("w:startOverride", NS) if override is not None else None
        if start_override is not None:
            start = start_override
        return {"level": level, "format": format_name,
                "text": attr(text, "val") if text is not None else "",
                # Absent, non-numeric and oversized values record 0.
                "start": (decimal(attr(start, "val")) or 0) if start is not None else 0}

    def blocks(self, node: Element) -> str:
        parts = []
        children = list(node)
        index = 0
        while index < len(children):
            first, child = index, children[index]
            # A paragraph whose mark is a tracked deletion, or a drop cap, runs on into the next one.
            while (joined := joined_paragraph(children, index)) is not None:
                index = joined
            index += 1
            if child.tag == w("p"):
                value = self.paragraph(children[first:index])
                # A section's headers and footers follow the paragraph that ends it.
                breaks = [self.section_ends[p] for p in children[first:index] if p in self.section_ends]
                if breaks:
                    value = "\n\n".join(part for part in (value, *breaks) if part)
            elif child.tag == w("tbl"):
                value = self.table(child)
            elif child.tag in {w("sectPr"), w("tcPr"), w("trPr"), w("tblPr"), w("tblGrid"), w("sdtPr"), w("sdtEndPr")}:
                continue
            elif child.tag in COMMENT_MARKERS:
                self.comment_marker(child)  # block-level range markers, e.g. between paragraphs
                continue
            elif child.tag in {w("del"), w("moveFrom")}:
                self.inline(child)  # record review, omit deleted blocks
                continue
            elif child.tag in EQUATIONS:
                # Body and cell content may hold math directly: it is a paragraph of its own.
                self.record_objects(child)
                value = self.unformatted_emit(self.equation_text(child))
                self.emit("", " ")  # a paragraph boundary, as after a w:p
            elif child.tag == f"{{{MC}}}AlternateContent" and (branch := self.branch(child)) is not None:
                value = self.blocks(branch)  # one copy of block-level text box content
            elif child.tag == f"{{{MC}}}AlternateContent":
                # Without a text box every copy's prose is still read, but images come from one copy.
                chosen, values = self.image_branch(child), []
                for copy in child:
                    self.unselected += copy is not chosen
                    try:
                        values.append(self.blocks(copy))
                    finally:
                        self.unselected -= copy is not chosen
                value = "\n\n".join(v for v in values if v)
            elif child.tag in {w("altChunk"), w("drawing"), w("pict"), w("object")}:
                text, boxes = self.anchor(child)
                value = "\n\n".join(part for part in (plain(text), *boxes) if part)
            else:
                if child.tag in {w("ins"), w("moveTo")}:
                    self.review.append({"kind": child.tag.rsplit("}", 1)[-1], "author": attr(child, "author"),
                                        "text": self.raw_text(child), "part": self.part})
                value = self.blocks(child)
            if value:
                parts.append(value)
        return "\n\n".join(parts)

    def table_items(self, node: Element, tag: str) -> Iterator[Element]:
        """Unwrap content controls without descending into nested tables."""
        for child in node:
            if child.tag == w(tag):
                yield child
            elif child.tag in {w("sdt"), w("sdtContent"), w("customXml"), w("ins"), w("moveTo")}:
                if child.tag in {w("ins"), w("moveTo")}:
                    self.warn("Tracked table structure changes are only partially represented; inspect the DOCX.")
                yield from self.table_items(child, tag)
            elif child.tag in {w("del"), w("moveFrom")}:
                self.inline(child)
            elif child.tag in COMMENT_MARKERS:
                self.comment_marker(child)

    def table(self, node: Element) -> str:
        """A table between [Table] and [/Table] markers, one row at a time.

        A row whose cells each render as one prose line is one line, ``| A | 10 |`` (see
        row_line), so an edited cell shows its whole row and an inserted or deleted row is one
        added or removed line; consecutive such rows sit on adjacent lines. Any other row (a
        cell with several sentences or paragraphs, a line break, a list item, or a nested
        table, note, text box, chart or diagram block) keeps explicit [Row], [Cell] and [/Row]
        markers, as Markdown pipes cannot hold multi-line cells unambiguously.

        A row that starts or ends part-way across the table (w:gridBefore, w:gridAfter) gets an
        (empty) cell per skipped grid column before or after its own cells, exactly as the plain
        empty w:tc a LibreOffice save writes for each, so the save changes nothing and each cell
        stays under its column (see skipped_columns and MAX_SKIPPED_GRID_CELLS).
        """
        self.features["tables"] += 1
        grid = node.find("w:tblGrid", NS)
        columns = 0 if grid is None else len(grid.findall("w:gridCol", NS))
        cap = columns or MAX_SKIPPED_GRID_COLUMNS
        blocks = ["[Table]"]
        # The current run of flat row lines, joined once when a block row or the table ends.
        flat_rows: list[str] = []
        for row in self.table_items(node, "tr"):
            if any(mark.tag == w("del") for mark in row_marks(row)):
                if self.deleted_content(row):
                    self.warn("Tracked table structure changes are only partially represented; inspect the DOCX.")
                continue
            cells: list[tuple[str | None, str | None, str]] = []
            flat = True
            for cell in self.table_items(row, "tc"):
                span = cell.find("w:tcPr/w:gridSpan", NS)
                merge = cell.find("w:tcPr/w:vMerge", NS)
                items = self.block_items
                text = self.blocks(cell) or "(empty)"
                values = (None if span is None else attr(span, "val"),
                          None if merge is None else attr(merge, "val", "continue"))
                # A \x00 placeholder stands for a note block, which is never inline.
                flat = (flat and self.block_items == items and "\n" not in text and "\x00" not in text
                        and all(value is None or value.isprintable() for value in values))
                cells.append((*values, text))
            if cells:
                props = row.find("w:trPr", NS)
                before, after = (skipped_columns(props, name, cap) for name in ("gridBefore", "gridAfter"))
                budget = MAX_SKIPPED_GRID_CELLS - self.skipped_grid_cells
                if before + after > budget:
                    self.warn(SKIPPED_GRID_WARNING)
                    before = min(before, budget)
                    after = min(after, budget - before)
                self.skipped_grid_cells += before + after
                empty: tuple[str | None, str | None, str] = (None, None, "(empty)")
                cells = [empty] * before + cells + [empty] * after
            if flat and cells:
                flat_rows.append(row_line(cells))
                continue
            if flat_rows:
                blocks.append("\n".join(flat_rows))
                flat_rows = []
            blocks.append("[Row]")
            for span_val, merge_val, text in cells:
                label = "[Cell"
                if span_val is not None:
                    label += " span=" + span_val
                if merge_val is not None:
                    label += " vertical-merge=" + merge_val
                blocks.extend([label + "]", text])
            blocks.append("[/Row]")
        if flat_rows:
            blocks.append("\n".join(flat_rows))
        blocks.append("[/Table]")
        return "\n\n".join(blocks)

    def deleted_content(self, node: Element) -> bool:
        """Read content prose leaves out, such as a deleted table row: record its tracked changes
        as inline() does and track its comment markers and note references as skip_markers()
        does. Return whether it holds visible content outside a tracked deletion, which drops out
        of prose without a review entry."""
        visible = False
        for child in node:
            tag, local = child.tag, child.tag.rsplit("}", 1)[-1]
            if tag in DELETED_MARKS:
                self.inline(child)  # records the deletion and skips its markers
                continue
            if tag in INSERTED_MARKS:
                self.review.append({"kind": local, "author": attr(child, "author"),
                                    "text": self.raw_text(child), "part": self.part})
            if local.endswith("Pr") or local in {"tblGrid", "sdtEndPr", "tblPrEx"}:
                continue  # properties, including the row's own tracked mark
            if tag in COMMENT_MARKERS:
                self.comment_marker(child)
            elif tag in NOTE_REFERENCES:
                self.unshown_notes.add(note_key(child))
                visible = True
            elif tag == w("t"):
                visible = visible or bool((child.text or "").strip())
            elif tag == w("sym") and (char := self.font_text(child)) is not None:
                visible = visible or bool(char.strip())
            elif empty_pict(child):
                pass
            elif tag == f"{{{MC}}}AlternateContent":
                branch = self.branch(child)
                if branch is None:
                    self.skip_markers(child)
                    visible = True
                else:
                    visible = self.deleted_content(branch) or visible
                continue
            elif tag in EQUATIONS or local in {"sym", "noBreakHyphen", "softHyphen", "drawing", "pict", "object", "altChunk"}:
                visible = True
            visible = self.deleted_content(child) or visible
        return visible

    def audit(self, tree: Element, rendered: bool = True) -> None:
        """Warn for markup in ``tree`` that prose and metadata do not represent. ``rendered`` is
        False for a part whose prose is never rendered (comments, read as raw text), where shapes
        without text show no [Shape] line and so keep their warnings."""
        shape_wrappers = frozenset({w("drawing"), w("pict")}) if rendered else frozenset()
        # This small allowlist is intentionally conservative: unknown constructs warn.
        known = set("document body p r t delText tab br cr noBreakHyphen softHyphen pPr rPr sectPr tbl tr tc tblPr trPr tcPr tblGrid gridCol sdt sdtContent sdtPr sdtEndPr customXml smartTag ins del moveFrom moveTo hyperlink bookmarkStart bookmarkEnd proofErr permStart permEnd commentRangeStart commentRangeEnd commentReference annotationRef footnoteReference endnoteReference footnotes footnote endnotes endnote footnoteRef endnoteRef comments comment hdr ftr fldChar instrText delInstrText fldSimple lastRenderedPageBreak moveFromRangeStart moveFromRangeEnd moveToRangeStart moveToRangeEnd ptab ruby rt rubyBase rubyPr dir bdo tblPrEx sym".split())
        def visit_form(node: Element) -> None:
            for child in node:
                if child.tag not in FORM_DATA[node.tag]:
                    visit(child)
                elif child.tag in FORM_DATA:
                    visit_form(child)

        # Paragraph-mark changes prose applies (see represented_marks); found per container, so
        # before the paragraphs holding them are visited.
        represented: set[Element] = set()

        def visit(node: Element, math: bool = False, placeholder: bool = False) -> None:
            # ``placeholder``: inside an mc:AlternateContent shown as its placeholder, up to a
            # paragraph (a block-level copy's paragraphs are shown), where VML pictures still warn.
            local = node.tag.rsplit("}", 1)[-1]
            placeholder = placeholder and node.tag != w("p")
            represented.update(represented_marks(node))
            if node.tag == w("tr"):
                marks = row_marks(node)  # prose shows inserted rows and omits deleted ones
                represented.update(marks)
                if any(mark.tag == w("del") for mark in marks):
                    # Word marks a deleted row's paragraph marks deleted too; the whole row is omitted.
                    represented.update(m for paragraph in node.iter(w("p")) for m in mark_revisions(paragraph))
            # Math is rendered as linear text, which warns for math elements it does not know.
            math = math or node.tag in EQUATIONS
            if node.tag == w("ffData"):
                visit_form(node)  # form field data whose meaning is recorded, see FORM_DATA
                return
            if node.tag == f"{{{MC}}}AlternateContent" and (branch := self.branch(node)) is not None:
                # Only the copy holding the rendered text box is read.
                represented.update(represented_marks(branch))
                for child in branch:
                    visit(child, math)
                return
            if node.tag == f"{{{MC}}}AlternateContent" and (copy := self.image_branch(node)) is not None:
                if len(copy) and all(self.recognised_drawing(child) for child in copy):
                    return  # the copy whose images and objects are recorded holds only recognised graphics
                if (drawings := branch_drawings(copy)) is not None and (
                        all(picture_only(drawing) for drawing in drawings)
                        or (rendered and all(textless_shape(drawing) for drawing in drawings))):
                    for child in copy:
                        if child.tag == w("r"):
                            for prop in child.findall("w:rPr", NS):
                                visit(prop, math)
                    return  # a picture-only or shape-only copy (including such runs) shows its lines in prose
            if empty_pict(node):
                return  # Word shows nothing for it, nor does prose
            if self.recognised_drawing(node) or (
                    (picture_pict(node) or (node.tag in shape_wrappers and textless_shape(node))
                     or (rendered and node.tag in CONTROL_WRAPPERS and form_controls(node))) and not placeholder):
                return  # inline() notes the picture, chart, diagram, shape or form control; its wrapper adds nothing
            if node.tag in {w("drawing"), w("pict"), w("txbxContent")}:
                # A rendered text box: audit its Word content, not the shape markup around it.
                # inline() warns for pictures or charts that share the shape.
                boxes = self.text_boxes(node)
                if boxes:
                    for box in boxes:
                        represented.update(represented_marks(box))
                        for child in box:
                            visit(child)
                    return
            if node.tag.startswith("{" + W + "}") and local not in known:
                self.warn(f"Unsupported Word construct {local}; its semantics are not fully compared.")
            # Properties only (w:tblPrEx: a row's table property exceptions); their notes, not their markup.
            if local.endswith("Pr") or local in {"tblGrid", "sdtEndPr", "tblPrEx"}:
                for descendant in node.iter():
                    name = descendant.tag.rsplit("}", 1)[-1]
                    if name in {"vanish", "webHidden", "specVanish"}:
                        self.warn("Hidden text is included; visibility formatting is not applied.")
                    if descendant in represented:
                        continue
                    if name.endswith("Change") or name in {"ins", "del", "moveFrom", "moveTo", "cellIns", "cellDel", "cellMerge"}:
                        self.warn("Tracked formatting or structure changes are not fully represented; inspect the DOCX.")
                return
            if not node.tag.startswith("{" + W + "}") and not (math and node.tag.startswith("{" + M + "}")):
                self.warn(f"Unsupported XML construct {local}; content may be omitted or approximate.")
            placeholder = placeholder or node.tag == f"{{{MC}}}AlternateContent"
            for child in node:
                visit(child, math, placeholder)
        visit(tree)

    def recognised_drawing(self, node: Element) -> bool:
        """Whether ``node`` is a w:drawing whose graphics all hold only pictures, charts or
        SmartArt diagrams, which are recorded and noted on their own."""
        if node.tag != w("drawing"):
            return False
        frames = list(node.iter(GRAPHIC_DATA))
        return bool(frames) and all(len(frame) and all(item.tag in RECOGNISED_GRAPHICS for item in frame)
                                    for frame in frames)

    def recorded(self) -> tuple[int, ...]:
        """How much metadata has been recorded so far, to tell whether reading a part added any."""
        return (len(self.warnings), len(self.review), len(self.links), len(self.fields), len(self.lists),
                len(self.list_runs), len(self.images), len(self.media), len(self.objects), len(self.formatting),
                len(self.comment_ranges), len(self.comment_refs), len(self.note_refs), len(self.unshown_notes),
                len(self.chart_hashes), self.block_items, sum(self.features.values()))

    def render_part(self, part: str, tree: Element, label: str | None = None) -> str:
        """Render a story part; metadata records ``label`` as its location when given."""
        self.part, self.rels = label or part, self.relationships(part)
        self.source, self.root = part, self.part_roots.get(part, tree)
        self.story, self.open_ranges = [], {}
        self.audit(tree)
        value = self.blocks(tree)
        self.close_open_ranges()
        self.close_fields_from(0)
        return value

    def close_fields_from(self, base: int) -> None:
        """Close, with a warning, the fields still open at the end of a story whose fields start
        at ``base`` in the stack, so they do not run into the enclosing story."""
        if len(self.field_stack) > base:
            self.warn("Unclosed field codes found; saved display text may be incomplete.")
            while len(self.field_stack) > base:
                self.close_field()

    def header_footer_plan(self, body: Element,
                           main_rels: Relationships) -> list[list[tuple[str, str, str | None]]]:
        """The header and footer blocks at each section boundary, as (label, part, inherited)
        in order.

        Boundary 0 is the start of the body, boundary k the end of section k - 1 and the start
        of section k, and the last boundary the end of the body. Only what Word shows counts: a
        first-page reference needs w:titlePg, an even-page one w:evenAndOddHeaders; a section
        without a reference of a type inherits the previous section's; and a part shows once,
        where it first shows. ``inherited`` is the part the section would show without its own
        reference of that type (the previous section's), or None when there is none.
        """
        targets = {rid: target for rid, (kind, target, external) in main_rels.items()
                   if kind in {"header", "footer"} and not external}
        settings = next((target for kind, target, external in main_rels.values()
                         if kind == "settings" and not external and target in self.names), None)
        even = settings is not None and flag(self.xml(settings).find("w:evenAndOddHeaders", NS))
        breaks = list(section_breaks(body))
        sections: list[Element | None] = [sect for _, sect in breaks]
        sections.append(body.find("w:sectPr", NS))
        for paragraph, _ in breaks:
            self.section_ends[paragraph] = ""
        plan: list[list[tuple[str, str, str | None]]] = [[] for _ in range(len(sections) + 1)]
        current: dict[tuple[str, str], str | None] = {}
        planned: set[str] = set()
        for index, sect in enumerate(sections):
            previous = dict(current)
            if sect is not None:
                for kind in ("header", "footer"):
                    for ref in sect.findall(f"w:{kind}Reference", NS):
                        ref_type = attr(ref, "type", "default")
                        if ref_type in HEADER_FOOTER_TYPES:
                            current[kind, ref_type] = targets.get(ref.get(f"{{{R}}}id"))
            title = sect is not None and flag(sect.find("w:titlePg", NS))
            active = {"default": True, "first": title, "even": even}
            for kind, boundary in (("header", index), ("footer", index + 1)):
                for ref_type in HEADER_FOOTER_TYPES:
                    part = current.get((kind, ref_type))
                    inherited = previous.get((kind, ref_type))
                    if active[ref_type] and part is not None and (part not in planned or part != inherited):
                        planned.add(part)
                        plan[boundary].append((header_footer_label(kind, ref_type), part, inherited))
        for boundary, (paragraph, _) in enumerate(breaks, start=1):
            if plan[boundary]:
                self.section_ends[paragraph] = f"\x00s{boundary}\x00"
            else:
                del self.section_ends[paragraph]
        return plan

    def linked_parts(self, part: str) -> list[str]:
        """The package parts ``part`` relates to, without failing on relationships no rendered
        story reads: an unreadable or escaping relationship simply links nowhere here."""
        return [target for _, target in self.typed_links(part)]

    def typed_links(self, part: str) -> list[tuple[str, str]]:
        """(relationship type, target part) for each package part ``part`` relates to, read as
        leniently as ``linked_parts``."""
        if part in self.part_rels:
            return [(kind, target) for kind, target, external in self.part_rels[part].values() if not external]
        path = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
        if path not in self.names:
            return []
        try:
            rels = self.xml(path)
        except DocumentError:
            return []
        links = []
        for rel in rels:
            if rel.get("TargetMode") != "External":
                target = posixpath.normpath(posixpath.join(posixpath.dirname(part), rel.get("Target", ""))).lstrip("/")
                if not target.startswith("../"):
                    links.append((rel.get("Type", "").rsplit("/", 1)[-1], target))
        return links

    def quiet_parts(self, main_rels: Relationships) -> set[str]:
        """Parts that hold no document content beyond the always-quiet ``QUIET_PARTS``: those
        ``word/document.xml`` relates to as Word 2010 styles or people, a glossary document's
        own support parts, and empty Word bibliography stores with their item properties."""
        quiet = {target for kind, target, external in main_rels.values()
                 if kind in QUIET_RELATIONSHIPS and not external}
        glossaries = {target for kind, target, external in main_rels.values()
                      if kind == "glossaryDocument" and not external}
        for glossary in glossaries | ({"word/glossary/document.xml"} & self.names):
            quiet.update(target for kind, target in self.typed_links(glossary) if kind in GLOSSARY_SUPPORT)
        quiet.update(name for name in self.names if name.startswith("word/glossary/theme/")
                     or (posixpath.dirname(name) == "word/glossary"
                         and posixpath.splitext(posixpath.basename(name))[0] in GLOSSARY_SUPPORT))
        quiet -= glossaries
        for name in sorted(self.names):
            if posixpath.dirname(name) == "customXml" and re.fullmatch(r"item\d+\.xml", posixpath.basename(name)):
                try:
                    root = self.xml(name)
                except DocumentError:
                    continue  # an unreadable store may hold sources, so it still warns
                if root.tag == f"{{{BIBLIOGRAPHY}}}Sources" and root.find(f"{{{BIBLIOGRAPHY}}}Source") is None:
                    quiet.add(name)
                    quiet.update(target for kind, target in self.typed_links(name) if kind == "customXmlProps")
        return quiet

    def reachable(self, starts: Iterable[str], skip: set[str]) -> set[str]:
        """Every part reachable through relationships from ``starts``, not passing through ``skip``."""
        seen: set[str] = set()
        stack = [part for part in starts if part not in skip]
        while stack:
            part = stack.pop()
            if part not in seen:
                seen.add(part)
                stack.extend(target for target in self.linked_parts(part) if target not in skip)
        return seen

    def extract(self) -> Extraction:
        if "word/document.xml" not in self.names:
            raise DocumentError("missing word/document.xml; expected a standard DOCX package")
        main = self.xml("word/document.xml")
        body = main.find("w:body", NS)
        if main.tag != w("document") or body is None:
            raise DocumentError("unsupported Word XML dialect or missing document body (Strict OOXML is not supported)")
        main_rels = self.relationships("word/document.xml")
        supported = {"word/document.xml"}
        # Paragraph ID -> w15:commentEx (reply parent and resolved state); the first entry wins.
        extended: dict[str, Element] = {}
        for kind, target, external in main_rels.values():
            if kind == "styles" and not external:
                if target not in self.names:
                    raise DocumentError(f"missing related part {target}")
                styles = self.xml(target)
                self.styles = {attr(s, "styleId"): s for s in styles}
                self.run_defaults = styles.find("w:docDefaults/w:rPrDefault/w:rPr", NS)
                for style in styles.findall("w:style", NS):
                    if on_off(attr(style, "default")):
                        # The last style marked default for its type is the default (ECMA-376 17.7.4.17).
                        self.default_styles[attr(style, "type")] = attr(style, "styleId")
                supported.add(target)
            elif kind == "numbering" and not external:
                if target not in self.names:
                    raise DocumentError(f"missing related part {target}")
                numbering = self.xml(target)
                for node in numbering.findall("w:num", NS):
                    self.nums.setdefault(number_id(attr(node, "numId")), node)
                for node in numbering.findall("w:abstractNum", NS):
                    self.abstract_nums.setdefault(number_id(attr(node, "abstractNumId")), node)
                supported.add(target)
            elif kind == "commentsExtended" and not external:
                if target not in self.names:
                    raise DocumentError(f"missing related part {target}")
                for node in self.xml(target):
                    key = para_id(node.get(f"{{{W15}}}paraId", ""))
                    if node.tag == f"{{{W15}}}commentEx" and key:
                        extended.setdefault(key, node)
                supported.add(target)
        # All supported related stories are distinct. Headers and footers are placed by section.
        stories = sorted({(kind, target) for kind, target, external in main_rels.values()
                          if kind in {"footnotes", "endnotes", "comments"} and not external})
        header_footer_parts = sorted({target for kind, target, external in main_rels.values()
                                      if kind in {"header", "footer"} and not external})
        for part in header_footer_parts:
            if part not in self.names:
                raise DocumentError(f"missing related part {part}")
            supported.add(part)
        plan = self.header_footer_plan(body, main_rels) if header_footer_parts else []
        # Notes are indexed before any reference is read, so each reference knows its note.
        note_trees: dict[str, Element] = {}
        for kind, part in stories:
            if kind in {"footnotes", "endnotes"} and part in self.names:
                note_trees[part] = self.xml(part)
                self.note_kinds.add(kind[:-1])
                for note in note_trees[part]:
                    if attr(note, "type") not in NOTE_SEPARATORS:
                        self.notes.setdefault((kind[:-1], number_id(attr(note, "id"))), note)
        self.part_roots = {"word/document.xml": main, **note_trees}
        prose = [self.render_part("word/document.xml", body)]
        if plan:
            # The first section's headers open the prose; the last section's footers close the body.
            prose = ["\x00s0\x00" if plan[0] else "", *prose, f"\x00s{len(plan) - 1}\x00" if plan[-1] else ""]
        # Each note's text as rendered, read where notes were always read so metadata keeps its
        # order, then placed after its reference; notes nothing references follow at the end.
        note_texts: dict[Element, tuple[str, str]] = {}
        # Comment entries keep their place in review; anchors and threads are filled in once
        # every story is read. Each is (comment ID, entry, paraId of its last paragraph).
        comments: list[tuple[str, dict[str, str | int | bool | None], str]] = []
        for kind, part in stories:
            if part not in self.names:
                raise DocumentError(f"missing related part {part}")
            supported.add(part)
            tree = note_trees[part] if part in note_trees else self.xml(part)
            if kind == "comments":
                self.audit(tree, rendered=False)
                for comment in tree:
                    entry: dict[str, str | int | bool | None] = {
                        "kind": "comment", "author": attr(comment, "author"),
                        "text": self.raw_text(comment), "part": part}
                    self.review.append(entry)
                    comments.append((number_id(attr(comment, "id")), entry, self.last_paragraph_id(comment)))
                self.warn(COMMENT_NOTE)
            elif kind in {"footnotes", "endnotes"}:
                singular = kind[:-1]
                for note in tree:
                    if attr(note, "type") in NOTE_SEPARATORS:
                        continue
                    self.in_note = True
                    try:
                        note_texts[note] = singular, self.render_part(part, note)
                    finally:
                        self.in_note = False
        # Header and footer blocks, read in prose order once the body and notes are read. Each part
        # is rendered once; a non-empty part shows once, where it first appears. An empty part (no
        # prose, nothing recorded) shows no block where the part it replaces is missing or empty
        # too, since the pages look the same with no reference at all; one that blanks out an
        # inherited part with content keeps its (empty) block (including when a later section reuses
        # an earlier empty part to clear a running header). A replaced part that was never read
        # (not shown before) counts as having content.
        sections: list[str] = []
        empty: dict[str, bool] = {}
        shown_parts: set[str] = set()
        for boundary in plan:
            rendered: list[str] = []
            for label, part, inherited in boundary:
                if part not in empty:
                    before = self.recorded()
                    text = self.render_part(part, self.xml(part), label)
                    empty[part] = not text and self.recorded() == before
                    if not empty[part]:
                        shown_parts.add(part)
                        marker = label[0].upper() + label[1:]
                        rendered.append("\n\n".join((f"[{marker}]", text or "(empty)", f"[/{marker}]")))
                        continue
                elif part in shown_parts:
                    continue
                if inherited is None or empty.get(inherited, False):
                    continue
                marker = label[0].upper() + label[1:]
                rendered.append("\n\n".join((f"[{marker}]", "(empty)", f"[/{marker}]")))
            sections.append("\n\n".join(rendered))
        # A comment's position among all comments, by the paraId that w15:commentEx refers to.
        # Raw comment IDs and paraIds change when Word re-saves, so neither is recorded.
        positions: dict[str, int] = {}
        for position, (_, _, key) in enumerate(comments):
            if key:
                positions.setdefault(key, position)
        for position, (comment_id, entry, key) in enumerate(comments):
            ex = extended.get(key) if key and positions.get(key) == position else None
            # Without a matching w15:commentEx the state is unknown, never "not resolved".
            entry["resolved"] = None if ex is None else on_off(ex.get(f"{{{W15}}}done", ""))
            parent = None if ex is None else positions.get(para_id(ex.get(f"{{{W15}}}paraIdParent", "")))
            entry["reply_to"] = parent if parent != position else None
            if comment_id in self.comment_ranges:
                entry["anchor"], entry["anchor_part"] = self.comment_ranges[comment_id]
            elif comment_id in self.comment_refs:  # a point comment
                entry["anchor"], entry["anchor_part"] = "", self.comment_refs[comment_id]
            else:
                entry["anchor"] = entry["anchor_part"] = None
                self.warn(UNANCHORED_COMMENT_NOTE)
        supported.update(self.media)
        supported.update(self.chart_hashes)
        supported.update(self.control_parts)
        supported.update(self.unclaimed_previews())
        # Parts only a header or footer Word does not show relates to (its images, charts, …)
        # are left out with it, so they neither warn nor name their parts.
        unshown = set(header_footer_parts) - {part for boundary in plan for _, part, _ in boundary}
        if unshown:
            kept = self.reachable(["word/document.xml"], unshown)
            supported.update(self.reachable(unshown, set()) - kept)
        if any(sections) or unshown:
            self.warn(HEADER_FOOTER_NOTE)
        quiet = self.quiet_parts(main_rels)
        for name in sorted(self.names):
            if name in supported or name.endswith("/") or name.endswith(".rels") or name == "[Content_Types].xml" or name.startswith("docProps/"):
                continue
            if name in QUIET_PARTS or name in quiet or name.startswith("word/theme/"):
                continue
            self.warn(f"Unrendered package part: {name}; changes to its content are not compared.")
        # A note no shown reference uses (a later note with the same ID never is) still shows,
        # footnotes first, each in part order, so its text never disappears.
        shown = {self.notes[key] for key in (*self.note_refs, *self.unshown_notes) if key in self.notes}
        unreferenced = [note_block(kind, text) for order in ("footnote", "endnote")
                        for note, (kind, text) in note_texts.items() if kind == order and note not in shown]
        if unreferenced:
            self.warn(UNREFERENCED_NOTE_NOTE)
            prose.append("## Unreferenced notes\n\n" + "\n\n".join(unreferenced))
        blocks = {index: note_block(*note_texts[self.notes[key]]) for key, index in self.note_refs.items()}
        if self.features["footnote references"] and not any(k == "footnotes" for k, _ in stories):
            self.warn("Footnote references have no related footnotes part.")
        if self.features["endnote references"] and not any(k == "endnotes" for k, _ in stories):
            self.warn("Endnote references have no related endnotes part.")
        if any("alt" in image or "alt_title" in image for image in self.images):
            self.warnings.discard(IMAGE_NOTE)
            self.warn(IMAGE_ALT_NOTE)
        metadata = {"schema": 1, "view": "accept-insertions-omit-deletions",
                    "coverage": "partial-prose", "warnings": sorted(self.warnings),
                    "review": self.review, "hyperlinks": self.links, "fields": self.fields,
                    "lists": [{**entry, "levels": [entry["levels"][k] for k in sorted(entry["levels"])]}
                              for entry in self.lists.values()],
                    "list_runs": self.list_runs, "images": self.images}
        if self.objects:
            # Only when present, so documents without any of these objects keep their companions.
            metadata["objects"] = self.objects
        if self.formatting:
            # Likewise only when present, so documents using none of these properties keep theirs.
            metadata["formatting"] = self.formatting
        joined = "\n\n".join(p for p in prose if p)
        # A boundary whose blocks are all left out goes with the separator before it (after it,
        # at the start), as if it had never had a placeholder.
        text = SECTION_BOUNDARY.sub(
            lambda match: (match[1] or "") + sections[int(match[2])] if sections[int(match[2])] else "", joined)
        if (first := SECTION_PLACEHOLDER.match(joined)) and not sections[int(first[1])]:
            text = text.removeprefix("\n\n")
        text = NOTE_PLACEHOLDER.sub(lambda match: blocks[int(match[1])], text)
        return Extraction(text.rstrip() + "\n", metadata)


def ole_names(read: Callable[[int, int], bytes], size: int, names: set[str]) -> None:
    """Add the stream names directly under an OLE compound file's root storage to ``names``.

    ``read(offset, length)`` reads from the file, which is ``size`` bytes long. Reads at most
    MAX_OLE_SECTORS sectors; raises ValueError (or struct.error) at the first
    malformed or truncated structure or when the budget runs out, keeping the names
    found so far, so a hostile file only stops the listing early.
    """
    header = read(0, 512)
    if len(header) < 512:
        raise ValueError("truncated header")
    (major,) = struct.unpack_from("<H", header, 0x1A)
    (shift,) = struct.unpack_from("<H", header, 0x1E)
    if (major, shift) not in ((3, 9), (4, 12)):
        raise ValueError("unknown sector size")
    sector: int = 1 << int(shift)
    per_sector = sector // 4
    per_directory = sector // 128
    (first_directory,) = struct.unpack_from("<I", header, 0x30)
    (next_difat,) = struct.unpack_from("<I", header, 0x44)
    difat = list(struct.unpack_from("<109I", header, 0x4C))  # where the FAT sectors are
    fat: dict[int, bytes] = {}
    budget = MAX_OLE_SECTORS

    def load(number: int) -> bytes:
        nonlocal budget
        offset = (number + 1) * sector  # the header takes the first sector's place
        if number >= OLE_END or budget == 0 or offset + sector > size:
            raise ValueError("sector out of range")
        budget -= 1
        data = read(offset, sector)
        if len(data) != sector:
            raise ValueError("truncated sector")
        return data

    def following(number: int) -> int:
        nonlocal next_difat
        index, slot = divmod(number, per_sector)
        while index >= len(difat):
            entries = struct.unpack(f"<{per_sector}I", load(next_difat))
            difat.extend(entries[:-1])
            next_difat = entries[-1]
        if index not in fat:
            fat[index] = load(difat[index])
        return int(struct.unpack_from("<I", fat[index], slot * 4)[0])

    directory: list[bytes] = []
    seen_sectors: set[int] = set()
    next_directory: int | None = first_directory
    last_sector = first_directory

    def entry(number: int) -> bytes:
        nonlocal next_directory, last_sector
        sector_index, slot = divmod(number, per_directory)
        if sector_index >= MAX_OLE_SECTORS:
            raise ValueError("directory entry out of range")
        while len(directory) <= sector_index:
            current = following(last_sector) if next_directory is None else next_directory
            next_directory = None
            if current >= OLE_END or current in seen_sectors:
                raise ValueError("directory chain ended")
            seen_sectors.add(current)
            directory.append(load(current))
            last_sector = current
        start = slot * 128
        return directory[sector_index][start:start + 128]

    root = entry(0)
    if root[66] != 5:  # entry 0 is the root storage; its child is the root of its direct-children tree
        raise ValueError("missing root storage")
    (child,) = struct.unpack_from("<I", root, 76)
    seen: set[int] = {0}
    stack = [child] if child < OLE_END else []
    while stack:
        current = stack.pop()
        if current >= OLE_END or current in seen:
            continue
        seen.add(current)
        raw = entry(current)
        length, kind = struct.unpack_from("<HB", raw, 64)
        if kind not in (1, 2):  # storage or stream
            continue
        left, right = struct.unpack_from("<II", raw, 68)
        if left < OLE_END:
            stack.append(left)
        if right < OLE_END:
            stack.append(right)
        if kind == 2 and 2 <= length <= 64 and length % 2 == 0:
            names.add(raw[:length - 2].decode("utf-16-le", "replace"))


def not_a_package(stream: BinaryIO, committed: bool) -> tuple[str | None, bytes]:
    """Why ``stream`` is plainly not a DOCX package (or None if it may be one), and its first bytes.

    ``committed`` says it is a Git blob rather than a file, which changes the advice
    for a Git LFS pointer. Reads a bounded amount and leaves the stream at its start.
    """
    size = stream.seek(0, io.SEEK_END)
    stream.seek(0)
    start = stream.read(len(LFS_POINTER))
    try:
        if size == 0:
            return "the file is empty; if it is still being saved, finish saving and retry", start
        if start.startswith(LFS_POINTER):
            if committed:
                return ("it is a Git LFS pointer, not the document; Pilcrow reads committed documents without Git LFS, "
                        "so documents stored in Git LFS can't be reviewed from history"), start
            return 'it is a Git LFS pointer, not the document; run "git lfs pull" and retry', start
        if not start.startswith(OLE_SIGNATURE):
            return None, start
        names: set[str] = set()

        def read(offset: int, length: int) -> bytes:
            stream.seek(offset)
            return stream.read(length)

        # A truncated or malformed directory stops the listing: name what was found, else the file in general.
        with contextlib.suppress(ValueError, struct.error):
            ole_names(read, size, names)
        if "EncryptedPackage" in names:
            return ("it is a password-protected (encrypted) Office file; Pilcrow can't read encrypted documents. "
                    "Save a copy without a password and export that"), start
        if "WordDocument" in names:
            return ("it is a legacy Word 97-2003 .doc file with a .docx name; save it in Word Document (.docx) "
                    "format"), start
        return "it is an OLE compound file (such as a legacy Office file), not a DOCX package", start
    finally:
        stream.seek(0)


def open_package(file: Path | BinaryIO) -> ZipFile:
    """Open a DOCX package, naming what the input is instead when it is plainly not one.

    A file is read as it is in the work tree; anything else is a committed Git blob.
    """
    if isinstance(file, Path):
        with file.open("rb") as stream:
            problem, start = not_a_package(stream, committed=False)
    else:
        problem, start = not_a_package(file, committed=True)
    if problem is not None:
        raise DocumentError(f"cannot read DOCX: {problem}")
    try:
        return ZipFile(file)
    except BadZipFile as exc:
        if start.startswith(b"PK"):  # a ZIP still being written, or damaged: say what zipfile found
            raise
        raise DocumentError("cannot read DOCX: not a ZIP-based DOCX package; finish saving, check permissions, "
                            "and retry") from exc


def read_package(file: Path | BinaryIO) -> Extraction:
    with open_package(file) as package:
        infos = package.infolist()
        if len(infos) > MAX_ENTRIES:
            raise DocumentError(f"package has {len(infos)} entries; the safety limit is {MAX_ENTRIES}")
        total = sum(i.file_size for i in infos)
        if total > MAX_PACKAGE_BYTES:
            raise DocumentError(f"package is {total} bytes uncompressed; the safety limit is "
                                f"{size_label(MAX_PACKAGE_BYTES)}")
        for info in infos:
            if info.compress_type not in BOUNDED_COMPRESSION:
                raise DocumentError(f"{info.filename} uses ZIP compression method {info.compress_type}; "
                                    "DOCX packages may use only stored or deflate")
        if len({i.filename for i in infos}) != len(infos):
            raise DocumentError("duplicate ZIP entries")
        return Reader(package).extract()


def extract(source: Path | bytes) -> Extraction:
    """Extract a DOCX file, or a DOCX already read into memory, such as a Git blob.

    The same package limits apply to both. Only a file can change while it is
    read, so only a file is checked for that.
    """
    try:
        if isinstance(source, bytes):
            return read_package(io.BytesIO(source))
        before = source.stat()
        result = read_package(source)
        after = source.stat()
        if (before.st_ino, before.st_size, before.st_mtime_ns) != (after.st_ino, after.st_size, after.st_mtime_ns):
            raise DocumentError("document changed while reading; finish saving and retry")
        return result
    except (OSError, BadZipFile, RuntimeError, ValueError) as exc:
        if isinstance(exc, DocumentError):
            raise
        raise DocumentError(f"cannot read DOCX: {exc}; finish saving, check permissions, and retry") from exc
