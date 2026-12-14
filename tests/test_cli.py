"""Black-box regression tests built from small, generated OOXML packages.

The fixtures deliberately do not use Word, python-docx, or checked-in DOCX files.
Run with ``python -m unittest discover -s tests -v`` from the project root.
"""

from __future__ import annotations

import hashlib
import io
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from typing import Any
from unittest.mock import patch
from xml.etree import ElementTree
from xml.sax.saxutils import escape
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

PROJECT = Path(__file__).resolve().parents[1]
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_R = "http://schemas.openxmlformats.org/package/2006/relationships"


def paragraph(text: str, properties: str = "") -> str:
    return f'<w:p>{properties}<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r></w:p>'


def document(body: str) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W}" xmlns:r="{R}"><w:body>{body}</w:body></w:document>'
    )


MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
WPG = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture"
V = "urn:schemas-microsoft-com:vml"
TEXT_BOX_NOTE = (
    "Text box text is shown in [Text box] blocks after its anchoring paragraph; "
    "position, anchoring, wrapping and shape formatting are not compared."
)


def drawing_text_box(content: str, *, picture: bool = False) -> str:
    """A DrawingML text box shape (wps:wsp) as Word writes it, optionally grouped with a picture."""
    shape = (
        f'<wps:wsp xmlns:wps="{WPS}"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/>'
        '<a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></wps:spPr>'
        f'<wps:txbx><w:txbxContent>{content}</w:txbxContent></wps:txbx><wps:bodyPr rot="0" vert="horz"/></wps:wsp>'
    )
    uri = WPS
    if picture:
        uri = WPG
        shape = f'<wpg:wgp xmlns:wpg="{WPG}"><wpg:cNvGrpSpPr/><wpg:grpSpPr/>{shape}<pic:pic xmlns:pic="{PIC}"><pic:blipFill><a:blip r:embed="image1"/></pic:blipFill></pic:pic></wpg:wgp>'
    return (
        f'<w:drawing><wp:anchor xmlns:wp="{WP}" distT="0" distB="0" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
        '<wp:extent cx="1828800" cy="914400"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/>'
        f'<wp:docPr id="1" name="Text Box 1"/><wp:cNvGraphicFramePr/><a:graphic xmlns:a="{A}"><a:graphicData uri="{uri}">'
        f'{shape}</a:graphicData></a:graphic></wp:anchor></w:drawing>'
    )


def vml_text_box(content: str) -> str:
    """A legacy VML text box, as in older files and in mc:Fallback."""
    return (
        f'<w:pict><v:shapetype xmlns:v="{V}" id="_x0000_t202" coordsize="21600,21600" o:spt="202" '
        'xmlns:o="urn:schemas-microsoft-com:office:office" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/>'
        f'</v:shapetype><v:shape xmlns:v="{V}" id="Text Box 1" type="#_x0000_t202" style="position:absolute;width:144pt;height:72pt">'
        f'<v:textbox><w:txbxContent>{content}</w:txbxContent></v:textbox></v:shape></w:pict>'
    )


def modern_text_box(content: str, *, fallback: str | None = None, picture: bool = False) -> str:
    """mc:AlternateContent with a DrawingML Choice and a VML Fallback copy of the same text."""
    return (
        f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="wps">{drawing_text_box(content, picture=picture)}</mc:Choice>'
        f'<mc:Fallback>{vml_text_box(content if fallback is None else fallback)}</mc:Fallback></mc:AlternateContent>'
    )


def anchored(text: str, shape: str) -> str:
    """A paragraph with its own text and one shape in a following run."""
    return f'<w:p><w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r><w:r>{shape}</w:r></w:p>'


NUMBERING_REL = f'<Relationship Id="numbering" Type="{R}/numbering" Target="numbering.xml"/>'
LIST_NOTE = (
    "List boundaries and indentation are retained; bullet and number formats are recorded in "
    "metadata, but counter values and bullet glyphs are not reconstructed."
)
UNKNOWN_LIST_NOTE = (
    "Some list numbering formats could not be resolved (no numbering part, an unknown "
    "list or level, or style-linked numbering); they are recorded as unknown."
)


def list_item(text: str, num_id: str, ilvl: int = 0) -> str:
    return paragraph(text, f'<w:pPr><w:numPr><w:ilvl w:val="{ilvl}"/><w:numId w:val="{num_id}"/></w:numPr></w:pPr>')


def level(ilvl: int = 0, fmt: str = "bullet", text: str = "•", start: str | None = "1", *,
          style: str | None = None) -> str:
    start_xml = f'<w:start w:val="{start}"/>' if start is not None else ""
    style_xml = f'<w:pStyle w:val="{style}"/>' if style is not None else ""
    return f'<w:lvl w:ilvl="{ilvl}">{start_xml}<w:numFmt w:val="{fmt}"/>{style_xml}<w:lvlText w:val="{text}"/></w:lvl>'


def abstract_num(abstract_id: str, *levels: str) -> str:
    return f'<w:abstractNum w:abstractNumId="{abstract_id}">{"".join(levels)}</w:abstractNum>'


def num(num_id: str, abstract_id: str, overrides: str = "") -> str:
    return f'<w:num w:numId="{num_id}"><w:abstractNumId w:val="{abstract_id}"/>{overrides}</w:num>'


def numbering(*definitions: str) -> str:
    return f'<w:numbering xmlns:w="{W}">{"".join(definitions)}</w:numbering>'


IMAGE_NOTE = "Images are compared by content hash only; size, position, cropping, and alt text are not compared."
IMAGE_ALT_NOTE = "Images are compared by content hash and alt text; size, position, and cropping are not compared."
MISSING_IMAGE_NOTE = (
    "Some image relationships are missing or point to missing parts; "
    "those images are recorded without a hash."
)


def picture(rid: str, attribute: str = "embed") -> str:
    """An inline DrawingML picture referencing an image relationship."""
    return (
        f'<w:drawing><wp:inline xmlns:wp="{WP}"><a:graphic xmlns:a="{A}"><a:graphicData uri="{PIC}">'
        f'<pic:pic xmlns:pic="{PIC}"><pic:blipFill><a:blip r:{attribute}="{rid}"/></pic:blipFill></pic:pic>'
        '</a:graphicData></a:graphic></wp:inline></w:drawing>'
    )


def vml_picture(rid: str) -> str:
    """A legacy VML picture, as in older files and in mc:Fallback."""
    return f'<w:pict><v:shape xmlns:v="{V}" id="Picture 1" style="width:72pt;height:72pt"><v:imagedata r:id="{rid}"/></v:shape></w:pict>'


def quoted(value: str) -> str:
    """``value`` escaped for a double-quoted XML attribute."""
    return escape(value, {'"': "&quot;", "\n": "&#10;"})


def described_picture(rid: str, descr: str | None = None, *, own: str | None = None,
                      title: str | None = None) -> str:
    """An inline DrawingML picture with alt text on its wp:docPr (``descr``, ``title``) and on
    its pic:cNvPr (``own``), as Word writes it; None leaves an attribute out."""
    def attributes(**values: str | None) -> str:
        return "".join(f' {key}="{quoted(value)}"' for key, value in values.items() if value is not None)
    return (f'<w:drawing><wp:inline xmlns:wp="{WP}"><wp:extent cx="914400" cy="914400"/>'
            f'<wp:docPr id="1" name="Picture 1"{attributes(descr=descr, title=title)}/>'
            f'<a:graphic xmlns:a="{A}"><a:graphicData uri="{PIC}"><pic:pic xmlns:pic="{PIC}">'
            f'<pic:nvPicPr><pic:cNvPr id="0" name="cat.png"{attributes(descr=own)}/><pic:cNvPicPr/></pic:nvPicPr>'
            f'<pic:blipFill><a:blip r:embed="{rid}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic>'
            '</wp:inline></w:drawing>')


def vml_wordart(text: str) -> str:
    """Legacy VML WordArt: a v:shape drawing ``text`` along its v:textpath, with the shape type
    Word writes next to it (whose own v:textpath has no text)."""
    return (f'<w:pict><v:shapetype xmlns:v="{V}" id="_x0000_t136" coordsize="21600,21600" o:spt="136" '
            f'xmlns:o="urn:schemas-microsoft-com:office:office" path="m@7,l@8,m@5,21600l@6,21600e">'
            '<v:path textpathok="t" o:connecttype="custom"/><v:textpath on="t" fitshape="t"/></v:shapetype>'
            f'<v:shape xmlns:v="{V}" id="WordArt 1" type="#_x0000_t136" style="width:200pt;height:50pt" fillcolor="black">'
            f'<v:textpath style="font-family:&quot;Arial Black&quot;;v-text-kern:t" trim="t" fitpath="t" '
            f'string="{quoted(text)}"/></v:shape></w:pict>')


def wordart_entry(text: str, part: str = "word/document.xml") -> dict[str, Any]:
    return {"kind": "WordArt", "part": part, "text": text}


C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
DGM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
VML_O = "urn:schemas-microsoft-com:office:office"


def graphic(uri: str, content: str) -> str:
    """An inline DrawingML graphic frame holding ``content``."""
    return (f'<w:drawing><wp:inline xmlns:wp="{WP}"><a:graphic xmlns:a="{A}"><a:graphicData uri="{uri}">'
            f'{content}</a:graphicData></a:graphic></wp:inline></w:drawing>')


def chart(rid: str) -> str:
    """An inline DrawingML chart referencing a chart part relationship."""
    return graphic(C, f'<c:chart xmlns:c="{C}" r:id="{rid}"/>')


def smartart(data: str, layout: str = "dgmLayout", style: str = "dgmStyle", colors: str = "dgmColors") -> str:
    """An inline SmartArt diagram referencing its data, layout, quick-style and colour parts."""
    return graphic(DGM, f'<dgm:relIds xmlns:dgm="{DGM}" r:dm="{data}" r:lo="{layout}" r:qs="{style}" r:cs="{colors}"/>')


def ole_object(rid: str, prog_id: str = "Excel.Sheet.12", kind: str = "Embed") -> str:
    """A w:object with its VML preview shape and an o:OLEObject referencing the embedding."""
    return (f'<w:object><v:shape xmlns:v="{V}" id="_x0000_i1025" style="width:300pt;height:150pt"/>'
            f'<o:OLEObject xmlns:o="{VML_O}" Type="{kind}" ProgID="{escape(prog_id, {chr(34): "&quot;"})}" '
            f'ShapeID="_x0000_i1025" DrawAspect="Content" ObjectID="_1" r:id="{rid}"/></w:object>')


def alt_chunk(rid: str) -> str:
    return f'<w:altChunk r:id="{rid}"/>'


def rel(rid: str, kind: str, target: str, *, external: bool = False) -> str:
    """A relationship of type ``kind`` (e.g. chart, diagramData, oleObject, aFChunk)."""
    mode = ' TargetMode="External"' if external else ""
    return f'<Relationship Id="{rid}" Type="{R}/{kind}" Target="{target}"{mode}/>'


def part_entry(kind: str, data: str | None, part: str = "word/document.xml", **extra: str) -> dict[str, Any]:
    """The objects entry for an object whose target part holds ``data`` (None: missing)."""
    sha = None if data is None else hashlib.sha256(data.encode("utf-8")).hexdigest()
    return {"kind": kind, "part": part, "sha256": sha, **extra}


def chart_form(data: str) -> list[Any]:
    """The canonical form of a chart part: tag, sorted attributes, text and children, with each
    c:axId and c:crossAx value replaced by the order in which it first appears."""
    axes: dict[str, str] = {}

    def form(node: ElementTree.Element) -> list[Any]:
        attributes = sorted([key, value] for key, value in node.attrib.items())
        if node.tag in {f"{{{C}}}axId", f"{{{C}}}crossAx"}:
            attributes = [[key, axes.setdefault(value, str(len(axes))) if key == "val" else value]
                          for key, value in attributes]
        return [node.tag, attributes, node.text or "", [form(child) for child in node]]
    return form(ElementTree.fromstring(data))


def chart_entry(data: str, part: str = "word/document.xml") -> dict[str, Any]:
    """The objects entry for a chart whose part holds ``data``: the hash of its canonical form."""
    form = json.dumps(chart_form(data), ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    return {"kind": "chart", "part": part, "sha256": hashlib.sha256(form).hexdigest()}


M = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def math_run(text: str) -> str:
    return f"<m:r><m:t>{escape(text)}</m:t></m:r>"


def equation(content: str = "E=mc2", *, para: bool = False) -> str:
    """An OMML equation (m:oMath, or m:oMathPara around one); a plain string is one math run."""
    inner = content if content.startswith("<") else math_run(content)
    math = f'<m:oMath xmlns:m="{M}">{inner}</m:oMath>'
    return f'<m:oMathPara xmlns:m="{M}">{math}</m:oMathPara>' if para else math


def symbol(char: str = "F061", font: str = "Symbol") -> str:
    return f'<w:r><w:sym w:font="{font}" w:char="{char}"/></w:r>'


def equation_entry(form: list[Any], part: str = "word/document.xml") -> dict[str, Any]:
    """The objects entry for an equation whose canonical form is ``form``."""
    data = json.dumps(form, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    return {"kind": "equation", "part": part, "sha256": hashlib.sha256(data).hexdigest()}


def simple_form(text: str = "E=mc2") -> list[Any]:
    """The canonical form of ``equation(text)``."""
    return [f"{{{M}}}oMath", [], "", [[f"{{{M}}}r", [], "", [[f"{{{M}}}t", [], text, []]]]]]


def math_form(text: str) -> list[Any]:
    """The canonical form of ``math_run(text)``."""
    return [f"{{{M}}}r", [], "", [[f"{{{M}}}t", [], text, []]]]


def structure(name: str, *args: tuple[str, str], props: str = "") -> str:
    """An OMML structure m:<name> with its m:<name>Pr properties and (argument, content) children;
    plain-string content is one math run."""
    pr = f"<m:{name}Pr>{props}</m:{name}Pr>" if props else ""
    inner = "".join(f"<m:{arg}>{content if content.startswith('<') or not content else math_run(content)}</m:{arg}>"
                    for arg, content in args)
    return f"<m:{name}>{pr}{inner}</m:{name}>"


def energy(power: str = "2") -> str:
    """E=mc² as Word writes it: a run and a superscript."""
    return math_run("E=m") + structure("sSup", ("e", "c"), ("sup", power))


def energy_form(power: str = "2") -> list[Any]:
    """The canonical form of ``equation(energy(power))``."""
    return [f"{{{M}}}oMath", [], "", [math_form("E=m"), [f"{{{M}}}sSup", [], "", [
        [f"{{{M}}}e", [], "", [math_form("c")]], [f"{{{M}}}sup", [], "", [math_form(power)]]]]]]


MATH_NOTE = ("Equations are shown as linear [Math: …] text; layout, fonts and alignment are not compared, "
             "and equation fingerprints are in objects.")
SYMBOL_NOTE = ("Symbol-font characters (w:sym) are shown as their Unicode equivalents; "
               "the font is recorded in metadata.")
SYMBOL_WARNING = "Unsupported sym: content is not rendered in prose; inspect the DOCX in Word."
SYM_CONSTRUCT_WARNING = "Unsupported Word construct sym; its semantics are not fully compared."


def image_rel(rid: str, target: str, *, external: bool = False) -> str:
    mode = ' TargetMode="External"' if external else ""
    return f'<Relationship Id="{rid}" Type="{R}/image" Target="{target}"{mode}/>'


def image_entry(data: str, part: str = "word/document.xml") -> dict[str, Any]:
    raw = data.encode("utf-8")
    return {"part": part, "sha256": hashlib.sha256(raw).hexdigest(), "bytes": len(raw)}


def short_hash(data: str) -> str:
    """The hash a picture's prose line shows for media holding ``data``: ``[Image <hash>]`` (#132)."""
    return hashlib.sha256(data.encode("utf-8")).hexdigest()[:8]


def form_field(command: str, data: str, display: str = "", *, name: str | None = "Field1", rsid: str = "") -> str:
    """A legacy form field as Word writes it: ``data`` is the type-specific part of its w:ffData.

    Checkboxes and dropdowns have no display text; a text input's ``display`` is its value.
    """
    named = "" if name is None else f'<w:name w:val="{escape(name)}"/>'
    runs = '<w:r{rsid}><w:fldChar w:fldCharType="begin"><w:ffData>{named}<w:enabled/><w:calcOnExit w:val="0"/>{data}'
    runs += '</w:ffData></w:fldChar></w:r><w:r{rsid}><w:instrText xml:space="preserve"> {command} </w:instrText></w:r>'
    if display:
        runs += '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' + run(display)
    runs += '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    return runs.format(rsid=f' w:rsidR="{rsid}"' if rsid else "", named=named, data=data, command=command)


def checkbox(checked: str | None = "0", default: str | None = "0", *, name: str | None = "Check1", rsid: str = "") -> str:
    """A FORMCHECKBOX; "" for ``checked`` or ``default`` writes the element without w:val, None leaves it out."""
    def on_off(tag: str, value: str | None) -> str:
        return "" if value is None else f"<w:{tag}/>" if value == "" else f'<w:{tag} w:val="{value}"/>'
    data = f'<w:checkBox><w:sizeAuto/>{on_off("default", default)}{on_off("checked", checked)}</w:checkBox>'
    return form_field("FORMCHECKBOX", data, name=name, rsid=rsid)


def dropdown(*entries: str, result: str | None = "0", default: str | None = None, name: str | None = "Drop1") -> str:
    """A FORMDROPDOWN with ``entries``; None leaves w:result or w:default out."""
    data = "<w:ddList>" + ("" if result is None else f'<w:result w:val="{result}"/>')
    data += "" if default is None else f'<w:default w:val="{default}"/>'
    data += "".join(f'<w:listEntry w:val="{escape(entry)}"/>' for entry in entries) + "</w:ddList>"
    return form_field("FORMDROPDOWN", data, name=name)


def checkbox_entry(checked: bool, part: str = "word/document.xml") -> dict[str, Any]:
    """A checkbox's field entry: a form field's name is not recorded (#184)."""
    return {"command": "FORMCHECKBOX", "sha256": hashlib.sha256(b"FORMCHECKBOX").hexdigest(), "part": part,
            "form": {"type": "checkbox", "checked": checked}}


def dropdown_form(entries: list[str], selected: str | None) -> dict[str, Any]:
    return {"type": "dropdown", "entries": entries, "selected": selected}


def field_char(kind: str) -> str:
    return f'<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>'


def code(text: str) -> str:
    return f'<w:r><w:instrText xml:space="preserve">{escape(text)}</w:instrText></w:r>'


def complex_field(parts: str, result: str) -> str:
    """A complex field whose code is ``parts`` (instrText runs and nested fields) and whose
    displayed result is the runs ``result``."""
    return field_char("begin") + parts + field_char("separate") + result + field_char("end")


def continued(page: str = "1", pages: str = "3", *, display: str = "Continued on next page",
              command: str = "PAGE") -> str:
    """{ IF { PAGE } < { NUMPAGES } "Continued on next page" "" } with the inner fields' cached results."""
    return complex_field(
        code(" IF ") + complex_field(code(f" {command} "), run(page)) + code(" < ")
        + complex_field(code(" NUMPAGES "), run(pages)) + code(' "Continued on next page" "" '),
        run(display))


def field_entry(instruction: str, part: str = "word/document.xml") -> dict[str, Any]:
    return {"command": instruction.split(" ", 1)[0], "sha256": hashlib.sha256(instruction.encode()).hexdigest(),
            "part": part}


def volatile_docx(path: Path, date: str = "1 December 2026", ref_page: str = "3", pages: str = "12", *,
                  date_format: str = "d MMMM yyyy", page_command: str = "PAGE") -> None:
    """The #96 reproduction: a DATE and a PAGEREF in the body, and a footer reading
    Page { PAGE } of { NUMPAGES } (PAGE as a w:fldSimple), with the given cached results."""
    date_code, ref_code = code(' DATE \\@ "' + date_format + '" '), code(r" PAGEREF _Ref1 \h ")
    body = (f'<w:p>{run("Signed on ")}{complex_field(date_code, run(date))}{run(".")}</w:p>'
            f'<w:p>{run("See section 2 on page ")}{complex_field(ref_code, run(ref_page))}{run(".")}</w:p>'
            '<w:sectPr><w:footerReference w:type="default" r:id="footerRef"/></w:sectPr>')
    footer = (f'<w:ftr xmlns:w="{W}"><w:p>{run("Page ")}<w:fldSimple w:instr=" {page_command} "><w:r><w:t>1</w:t></w:r>'
              f'</w:fldSimple>{run(" of ")}{complex_field(code(" NUMPAGES "), run(pages))}</w:p></w:ftr>')
    make_docx(path, body, extra={"word/footer1.xml": footer}, relationships=rel("footerRef", "footer", "footer1.xml"))


def caption_docx(path: Path, titles: list[str], ref: str = "3", *, numbers: list[str] | None = None,
                 identifier: str = "Figure") -> None:
    """The #100 reproduction: one caption Figure { SEQ Figure \\* ARABIC }: <title>. per title, with
    cached results ``numbers`` (1, 2, … by default), then As { REF _Ref9 \\h } shows, … whose
    cached result is Figure ``ref``."""
    numbers = numbers or [str(index) for index in range(1, len(titles) + 1)]
    seq, cross_reference = code(f" SEQ {identifier} \\* ARABIC "), code(r" REF _Ref9 \h ")
    body = "".join("<w:p>" + run("Figure ") + complex_field(seq, run(number)) + run(f": {title}.") + "</w:p>"
                   for title, number in zip(titles, numbers, strict=True))
    body += ("<w:p>" + run("As ") + complex_field(cross_reference, run(f"Figure {ref}"))
             + run(" shows, the rate rises.") + "</w:p>")
    make_docx(path, body)


CHAPTER_STYLES = (f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>'
                  '<w:pPr><w:numPr><w:numId w:val="1"/></w:numPr><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>')
CHAPTER_NUMBERING = (f'<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0">'
                     '<w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading1"/>'
                     '<w:lvlText w:val="%1"/></w:lvl></w:abstractNum>'
                     '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>')


def chapter_docx(path: Path, chapters: list[tuple[str, list[str]]], *, first: int = 1,
                 instruction: str = r" STYLEREF 1 \s ") -> None:
    """The #103 reproduction: one numbered Heading1 paragraph per chapter, each followed by its
    captions Figure { STYLEREF 1 \\s }-{ SEQ Figure \\* ARABIC \\s 1 }: <title>., as Word's Insert
    Caption writes them with Include chapter number, with cached chapter numbers from ``first``."""
    seq = code(r" SEQ Figure \* ARABIC \s 1 ")
    body = ""
    for chapter, (heading, titles) in enumerate(chapters, start=first):
        body += paragraph(heading, '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>')
        body += "".join("<w:p>" + run("Figure ") + complex_field(code(instruction), run(str(chapter))) + run("-")
                        + complex_field(seq, run(str(index))) + run(f": {title}.") + "</w:p>"
                        for index, title in enumerate(titles, start=1))
    relationships = (f'<Relationship Id="styles" Type="{R}/styles" Target="styles.xml"/>'
                     f'<Relationship Id="numbering" Type="{R}/numbering" Target="numbering.xml"/>')
    make_docx(path, body, extra={"word/styles.xml": CHAPTER_STYLES, "word/numbering.xml": CHAPTER_NUMBERING},
              relationships=relationships)


LISTNUM_CLAUSE = r" LISTNUM NumberDefault \l 1 "


def clause_docx(path: Path, clauses: list[str], *, instruction: str = LISTNUM_CLAUSE, suffix: str = ")",
                first: int = 1, label: str = "") -> None:
    """The #109 reproduction: one paragraph per clause, starting with ``label`` and a field
    { ``instruction`` } whose cached result is its number from ``first`` followed by ``suffix``
    (1), 2), … for LISTNUM NumberDefault; pass "." for AUTONUM), then the clause's text."""
    make_docx(path, "".join("<w:p>" + run(label) + complex_field(code(instruction), run(f"{number}{suffix}"))
                            + run(f" {clause}") + "</w:p>" for number, clause in enumerate(clauses, start=first)))


def locked_field(parts: str, result: str, lock: str = "1") -> str:
    """A complex field locked against updates (w:fldLock on its begin)."""
    return (f'<w:r><w:fldChar w:fldCharType="begin" w:fldLock="{lock}"/></w:r>' + parts + field_char("separate")
            + result + field_char("end"))


HEADER_FOOTER_NOTE = ("Headers and footers are shown in [Header] and [Footer] blocks before and after the section "
                      "that uses them, each part once, without part names; first-page and even-page ones Word "
                      "does not show (no Different First Page or Different Odd & Even Pages) and unreferenced "
                      "ones are left out and not compared.")
VOLATILE_FIELD_NOTE = ("Page numbers, dates, times and document statistics from fields are shown as [PAGE], "
                       "[DATE], …, because Word and LibreOffice recompute them on open, print or save; "
                       "their values are not compared.")
FORM_FIELD_NOTE = ("Legacy form field checkbox and dropdown state is shown in prose and recorded in field "
                   "metadata; form field names and text form field settings are not compared.")
SEQ_FIELD_NOTE = ("Caption numbers from SEQ fields are shown as [SEQ], because Word renumbers them when a "
                  "caption is inserted; their values are not compared.")
STYLEREF_FIELD_NOTE = ("Chapter numbers from STYLEREF fields are shown as [STYLEREF], because Word renumbers "
                       "them when a heading is inserted; their values are not compared.")
LISTNUM_FIELD_NOTE = ("Automatic paragraph numbers from LISTNUM and AUTONUM fields are shown as [LISTNUM], "
                      "[AUTONUM], …, because Word renumbers them when a paragraph is inserted; their values "
                      "are not compared.")


def make_docx(
    path: Path,
    body: str,
    *,
    extra: dict[str, str] | None = None,
    relationships: str = "",
    churn: bool = False,
) -> None:
    """Write enough OPC structure for a conventional, self-contained DOCX."""
    parts = {
        "[Content_Types].xml": (
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            '</Types>'
        ),
        "_rels/.rels": (
            f'<Relationships xmlns="{PKG_R}"><Relationship Id="rId1" '
            f'Type="{R}/officeDocument" Target="word/document.xml"/></Relationships>'
        ),
        "word/document.xml": document(body),
        "word/_rels/document.xml.rels": f'<Relationships xmlns="{PKG_R}">{relationships}</Relationships>',
    }
    if extra:
        parts.update(extra)
    if churn:
        parts["docProps/core.xml"] = (
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dcterms="http://purl.org/dc/terms/"><dcterms:modified>2030-01-01T00:00:00Z</dcterms:modified></cp:coreProperties>'
        )
    path.parent.mkdir(parents=True, exist_ok=True)
    items = sorted(parts.items(), reverse=churn)
    with ZipFile(path, "w", ZIP_DEFLATED) as archive:
        for name, content in items:
            info = ZipInfo(name, date_time=(2030 if churn else 2020, 1, 2, 3, 4, 6))
            info.compress_type = ZIP_DEFLATED
            archive.writestr(info, content.encode("utf-8"))


COMMENTS_REL = f'<Relationship Id="comments" Type="{R}/comments" Target="comments.xml"/>'
COMMENT_NOTE = (
    "Comment text, authors, anchored text, replies, and resolved state are recorded; "
    "dates and rich formatting are not compared."
)
UNANCHORED_COMMENT_NOTE = (
    "Some comments are not anchored in any rendered part; "
    "their anchor is recorded as null."
)
UNCLOSED_COMMENT_NOTE = (
    "Some comment ranges are missing a start or an end; their anchors run "
    "from the start or to the end of the story part."
)


def extract_outputs(path: Path) -> dict[str, str]:
    """The SHA-256 of each companion Pilcrow writes for ``path``, read in process."""
    from pilcrow.extract import extract

    return {name: hashlib.sha256(data).hexdigest() for name, data in extract(path).outputs().items()}


def run(text: str) -> str:
    return f'<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def start(comment: str) -> str:
    return f'<w:commentRangeStart w:id="{comment}"/>'


def end(comment: str) -> str:
    """A range end followed by the reference run, as Word writes it."""
    return f'<w:commentRangeEnd w:id="{comment}"/>' + reference(comment)


def reference(comment: str) -> str:
    return f'<w:r><w:commentReference w:id="{comment}"/></w:r>'


W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
W15 = "http://schemas.microsoft.com/office/word/2012/wordml"


def comments_part(comments: dict[str, str], para_ids: dict[str, str] | None = None) -> str:
    """word/comments.xml with one comment by Ada per ID, in the given order.

    ``para_ids`` gives a comment ID's paragraph the w14:paraId that w15:commentEx refers to.
    """
    def comment_paragraph(comment: str, text: str) -> str:
        if para_ids is None or comment not in para_ids:
            return paragraph(text)
        return f'<w:p w14:paraId="{para_ids[comment]}" w14:textId="77777777">{run(text)}</w:p>'
    return f'<w:comments xmlns:w="{W}" xmlns:w14="{W14}">' + "".join(
        f'<w:comment w:id="{comment}" w:author="Ada">{comment_paragraph(comment, text)}</w:comment>'
        for comment, text in comments.items()) + "</w:comments>"


COMMENTS_EXT_REL = ('<Relationship Id="commentsExtended" Type="http://schemas.microsoft.com/office/2011/'
                    'relationships/commentsExtended" Target="commentsExtended.xml"/>')


def comments_extended(*entries: tuple[str, str | None, str | None]) -> str:
    """word/commentsExtended.xml with one w15:commentEx per (paraId, parent paraId, done)."""
    def entry(para: str, parent: str | None, done: str | None) -> str:
        parent_xml = f' w15:paraIdParent="{parent}"' if parent is not None else ""
        done_xml = f' w15:done="{done}"' if done is not None else ""
        return f'<w15:commentEx w15:paraId="{para}"{parent_xml}{done_xml}/>'
    return (f'<w15:commentsEx xmlns:w15="{W15}" xmlns:mc="{MC}" mc:Ignorable="w15">'
            + "".join(entry(*e) for e in entries) + "</w15:commentsEx>")


def dgm_point(model_id: str, *paragraphs: str, kind: str | None = None) -> str:
    """A SmartArt data model point with one a:p of one run per paragraph; none: no dgm:t."""
    kind_xml = f' type="{kind}"' if kind else ""
    text = "".join(f'<a:p><a:r><a:rPr lang="en-US"/><a:t>{escape(p)}</a:t></a:r></a:p>' for p in paragraphs)
    body = f"<dgm:t><a:bodyPr/><a:lstStyle/>{text}</dgm:t>" if paragraphs else ""
    return f'<dgm:pt modelId="{model_id}"{kind_xml}><dgm:prSet/><dgm:spPr/>{body}</dgm:pt>'


def dgm_cxn(src: str, dest: str, order: int = 0, kind: str | None = None) -> str:
    """A data model connection; without ``kind`` it is a parOf (parent/child) connection."""
    kind_xml = f' type="{kind}"' if kind else ""
    return (f'<dgm:cxn modelId="c{src}-{dest}"{kind_xml} srcId="{src}" destId="{dest}" '
            f'srcOrd="{order}" destOrd="0"/>')


def diagram_data(points: str, connections: str = "") -> str:
    """A SmartArt data part (dgm:dataModel) with the given points and connections."""
    return (f'<dgm:dataModel xmlns:dgm="{DGM}" xmlns:a="{A}"><dgm:ptLst>{points}</dgm:ptLst>'
            f"<dgm:cxnLst>{connections}</dgm:cxnLst><dgm:bg/><dgm:whole/></dgm:dataModel>")


def outline(*nodes: tuple[str, str, str]) -> str:
    """A data part for an outline of (id, parent id, text) nodes, the doc point being "0",
    siblings in the given order, with the transition and presentation points Word writes."""
    points, connections = [dgm_point("0", kind="doc")], []
    siblings: dict[str, int] = {}
    for node, parent, text in nodes:
        order = siblings[parent] = siblings.get(parent, -1) + 1
        points += [dgm_point(node, *([text] if text else [])), dgm_point(f"p{node}", "TRANS", kind="parTrans"),
                   dgm_point(f"s{node}", kind="sibTrans"), dgm_point(f"v{node}", "PRES", kind="pres")]
        connections += [dgm_cxn(parent, node, order), dgm_cxn(node, f"v{node}", 0, "presOf")]
    return diagram_data("".join(points), "".join(connections))


def object_parts(*, value: str = "10", workbook: str = "workbook v1", node: str = "Plan",
                 chunk: str = "Chunk text") -> dict[str, str]:
    """The parts a chart, a SmartArt diagram, an embedded workbook and an imported chunk point to."""
    return {
        "word/charts/chart1.xml": (f'<c:chartSpace xmlns:c="{C}" xmlns:r="{R}"><c:chart><c:plotArea><c:barChart>'
                                   f'<c:ser><c:val><c:numRef><c:numCache><c:pt idx="0"><c:v>{value}</c:v></c:pt>'
                                   '</c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart>'
                                   '<c:externalData r:id="rId1"/></c:chartSpace>'),
        "word/charts/_rels/chart1.xml.rels": (f'<Relationships xmlns="{PKG_R}">'
                                              + rel("rId1", "package", "../embeddings/chart_workbook.xlsx")
                                              + "</Relationships>"),
        "word/embeddings/chart_workbook.xlsx": "chart workbook bytes",
        "word/diagrams/data1.xml": outline(("1", "0", node)),
        "word/diagrams/layout1.xml": "<layout/>",
        "word/diagrams/quickStyle1.xml": "<quickStyle/>",
        "word/diagrams/colors1.xml": "<colors/>",
        "word/embeddings/Microsoft_Excel_Worksheet.xlsx": workbook,
        "word/afchunk.htm": f"<html><body><p>{chunk}</p></body></html>",
    }


# Relationships and a body for object_parts(): every object kind, inline and block-level.
OBJECT_RELS = (rel("chart", "chart", "charts/chart1.xml") + rel("dgmData", "diagramData", "diagrams/data1.xml")
               + rel("dgmLayout", "diagramLayout", "diagrams/layout1.xml")
               + rel("dgmStyle", "diagramQuickStyle", "diagrams/quickStyle1.xml")
               + rel("dgmColors", "diagramColors", "diagrams/colors1.xml")
               + rel("ole", "package", "embeddings/Microsoft_Excel_Worksheet.xlsx")
               + rel("chunk", "aFChunk", "afchunk.htm"))
OBJECT_BODY = (f'<w:p>{run("Results: ")}<w:r>{chart("chart")}</w:r><w:r>{smartart("dgmData")}</w:r>'
               f'<w:r>{ole_object("ole")}</w:r></w:p>{alt_chunk("chunk")}')



def chart_rich(*paragraphs: str) -> str:
    """A chart label (c:tx) as rich text, one a:p of one run per paragraph."""
    text = "".join(f'<a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:rPr lang="en-US"/><a:t>{escape(p)}</a:t></a:r></a:p>'
                   for p in paragraphs)
    return f"<c:tx><c:rich><a:bodyPr/><a:lstStyle/>{text}</c:rich></c:tx>"


def str_points(*values: str) -> str:
    return f'<c:ptCount val="{len(values)}"/>' + "".join(
        f'<c:pt idx="{i}"><c:v>{escape(v)}</c:v></c:pt>' for i, v in enumerate(values))


def chart_cached(*values: str) -> str:
    """A chart label (c:tx) as a cell reference with its cached string, as Word writes series names."""
    return f"<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache>{str_points(*values)}</c:strCache></c:strRef></c:tx>"


def chart_categories(*values: str) -> str:
    """A series's string categories (c:cat) from a cell range's cached strings."""
    return f"<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$9</c:f><c:strCache>{str_points(*values)}</c:strCache></c:strRef></c:cat>"


def chart_series(name: str = "", categories: str = "", value: str = "10") -> str:
    """A c:ser with a name (a c:tx), categories (a c:cat) and one cached data value."""
    return (f'<c:ser><c:idx val="0"/><c:order val="0"/>{name}{categories}<c:val><c:numRef><c:f>Sheet1!$B$2</c:f>'
            f'<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="1"/><c:pt idx="0"><c:v>{value}</c:v>'
            "</c:pt></c:numCache></c:numRef></c:val></c:ser>")


def chart_axis(kind: str, title: str = "", ax_id: str = "1") -> str:
    """An axis (c:catAx, c:valAx, ...), titled with a c:tx when ``title`` is given."""
    heading = f'<c:title>{title}<c:overlay val="0"/></c:title>' if title else ""
    return f'<c:{kind}><c:axId val="{ax_id}"/><c:scaling/><c:delete val="0"/>{heading}</c:{kind}>'


def chart_space(plot: str, title: str | None = None, *, deleted: str | None = None) -> str:
    """A chart part: a c:title holding ``title`` (a c:tx, or "" for none) and a plot area holding ``plot``."""
    heading = "" if title is None else f'<c:title>{title}<c:overlay val="0"/></c:title>'
    removed = "" if deleted is None else f"<c:autoTitleDeleted{deleted}/>"
    return (f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}" xmlns:r="{R}"><c:date1904 val="0"/><c:chart>{heading}{removed}'
            f'<c:plotArea><c:layout/>{plot}</c:plotArea><c:plotVisOnly val="1"/></c:chart>'
            '<c:externalData r:id="rId1"/></c:chartSpace>')


def quarterly(series_2026: str = "2026", category: str = "Q2", title: str = "Quarterly revenue") -> str:
    """A bar chart with a rich-text title and axis titles, two named series and shared categories."""
    quarters = chart_categories("Q1", category, "Q3")
    bars = chart_series(chart_cached("2025"), quarters) + chart_series(chart_cached(series_2026), quarters, "12")
    return chart_space(f'<c:barChart><c:barDir val="col"/>{bars}</c:barChart>'
                       + chart_axis("catAx", chart_rich("Quarter")) + chart_axis("valAx", chart_rich("Revenue (USD)"), "2"),
                       chart_rich(title))


def crossed_chart(ids: tuple[str, str] = ("111", "222"), *, crosses: tuple[str, str] | None = None,
                  value: str = "10", series: str = "2025", extra_axis: str = "") -> str:
    """A bar chart whose group lists its two axes by c:axId and whose axes cross each other by
    c:crossAx, as Word and LibreOffice write it; ``crosses`` overrides which axis each crosses."""
    cat, val = ids
    cat_crosses, val_crosses = crosses or (val, cat)
    group = (f'<c:barChart><c:barDir val="col"/>{chart_series(chart_cached(series), chart_categories("Q1", "Q2"), value)}'
             f'<c:axId val="{cat}"/><c:axId val="{val}"/></c:barChart>')
    axes = (f'<c:catAx><c:axId val="{cat}"/><c:scaling/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="{cat_crosses}"/>'
            f'</c:catAx><c:valAx><c:axId val="{val}"/><c:scaling/><c:delete val="0"/><c:axPos val="l"/>'
            f'<c:crossAx val="{val_crosses}"/></c:valAx>')
    return chart_space(group + axes + extra_axis, chart_rich("Revenue"))


QUARTERLY_BLOCK = ("[Chart]\n\nTitle: Quarterly revenue\nAxis title: Quarter\nAxis title: Revenue (USD)\n"
                   "Series: 2025\nSeries: 2026\nCategory: Q1\nCategory: Q2\nCategory: Q3\n\n[/Chart]")


def chart_parts(data: str, name: str = "word/charts/chart1.xml") -> dict[str, str]:
    """A chart part holding ``data``, with the embedded workbook it reads its values from."""
    rels = name.replace("charts/", "charts/_rels/") + ".rels"
    return {name: data, rels: f'<Relationships xmlns="{PKG_R}">{rel("rId1", "package", "../embeddings/chart_workbook.xlsx")}'
                              "</Relationships>",
            "word/embeddings/chart_workbook.xlsx": "chart workbook bytes"}


class CLITests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-test-")
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def cli(
        self, *args: str | Path, code: int = 0, cwd: Path | None = None, env: dict[str, str] | None = None,
    ) -> subprocess.CompletedProcess[str]:
        env = {**os.environ, **(env or {})}
        env["PYTHONPATH"] = os.pathsep.join((str(PROJECT / "src"), str(PROJECT), env.get("PYTHONPATH", "")))
        result = subprocess.run(
            [sys.executable, "-m", "pilcrow", *(str(arg) for arg in args)],
            cwd=cwd or self.root,
            env=env,
            capture_output=True,
            text=True,
            timeout=20,
        )
        self.assertEqual(result.returncode, code, f"args={args!r}\nstdout={result.stdout}\nstderr={result.stderr}")
        return result

    def companions(self, relative: str = "essay.docx") -> tuple[Path, Path]:
        base = self.root / ".pilcrow" / relative
        return Path(str(base) + ".prose.md"), Path(str(base) + ".meta.json")

    def exported(self, relative: str = "essay.docx") -> tuple[bytes, bytes]:
        prose, meta = self.companions(relative)
        self.assertTrue(prose.is_file(), str(prose))
        self.assertTrue(meta.is_file(), str(meta))
        json.loads(meta.read_text(encoding="utf-8"))
        return prose.read_bytes(), meta.read_bytes()

    def git(self, *args: str) -> str:
        result = subprocess.run(["git", *args], cwd=self.root, capture_output=True, text=True, timeout=20)
        self.assertEqual(result.returncode, 0, result.stderr)
        return result.stdout

    def init_git(self) -> None:
        self.git("init", "-q")
        self.git("config", "user.name", "Pilcrow Test")
        self.git("config", "user.email", "pilcrow@example.invalid")
        self.git("config", "commit.gpgsign", "false")

    def test_explicit_selection_is_required(self) -> None:
        self.cli("export", "--root", self.root, code=2)
        self.cli("check", "--root", self.root, code=2)
        self.assertFalse((self.root / ".pilcrow").exists())

    def test_all_and_paths_cannot_be_combined(self) -> None:
        make_docx(self.root / "essay.docx", paragraph("A sentence."))
        self.cli("export", "essay.docx", "--all", "--root", self.root, code=2)
        self.assertFalse((self.root / ".pilcrow").exists())

    def test_export_and_check_preserve_read_only_source(self) -> None:
        source = self.root / "essay.docx"
        make_docx(source, paragraph("A complete sentence."))
        source.chmod(0o444)
        original = source.read_bytes()
        before = source.stat()
        self.cli("export", source, "--root", self.root)
        self.cli("check", source, "--root", self.root)
        prose, _ = self.exported()
        self.assertIn(b"A complete sentence.", prose)
        after = source.stat()
        self.assertEqual(source.read_bytes(), original)
        self.assertEqual((after.st_mode, after.st_mtime_ns), (before.st_mode, before.st_mtime_ns))

    def test_repeat_exports_are_byte_identical(self) -> None:
        source = self.root / "essay.docx"
        make_docx(source, paragraph("Café, İstanbul, and naïve prose."))
        self.cli("export", source, "--root", self.root)
        before = self.exported()
        self.cli("export", source, "--root", self.root)
        self.assertEqual(self.exported(), before)

    def test_run_splits_and_save_churn_do_not_change_companions(self) -> None:
        source = self.root / "essay.docx"
        make_docx(source, paragraph("A single uninterrupted sentence."))
        self.cli("export", source, "--root", self.root)
        before = self.exported()
        original_zip = source.read_bytes()
        split = (
            '<w:p w:rsidR="12345678"><w:r w:rsidRPr="87654321"><w:t xml:space="preserve">A single </w:t></w:r>'
            '<w:r><w:t>uninterrupted</w:t></w:r><w:r><w:t xml:space="preserve"> sentence.</w:t></w:r></w:p>'
        )
        make_docx(source, split, churn=True)
        self.assertNotEqual(source.read_bytes(), original_zip)
        self.cli("check", source, "--root", self.root)
        self.cli("export", source, "--root", self.root)
        self.assertEqual(self.exported(), before)

    def test_localized_prose_edit_is_visible_and_check_is_read_only(self) -> None:
        source = self.root / "essay.docx"
        make_docx(source, paragraph("First paragraph.") + paragraph("Second paragraph.") + paragraph("Third paragraph."))
        self.cli("export", source, "--root", self.root)
        before = self.exported()
        make_docx(source, paragraph("First paragraph.") + paragraph("Revised second paragraph.") + paragraph("Third paragraph."))
        self.cli("check", source, "--root", self.root, code=1)
        self.assertEqual(self.exported(), before, "check must not regenerate stale files")
        self.cli("export", source, "--root", self.root)
        after = self.exported()
        self.assertEqual(after[0], before[0].replace(b"Second paragraph.", b"Revised second paragraph."))
        self.cli("check", source, "--root", self.root)

    def test_sentences_get_lines_while_paragraph_boundaries_remain(self) -> None:
        make_docx(
            self.root / "essay.docx",
            paragraph("Dr. Smith cites Art. 12. The value is 3.14. Is this clear? Yes!")
            + paragraph("A separate paragraph."),
        )
        self.cli("export", "essay.docx", "--root", self.root)
        prose = self.exported()[0].decode("utf-8")
        self.assertIn("The value is 3.14.\nIs this clear?\nYes!\n\nA separate paragraph.", prose)
        self.assertIn("Dr. Smith", prose)
        self.assertNotIn("Dr.\n", prose)

    def test_missing_or_edited_companions_are_stale(self) -> None:
        source = self.root / "essay.docx"
        make_docx(source, paragraph("A sentence."))
        self.cli("check", source, "--root", self.root, code=1)
        self.assertFalse((self.root / ".pilcrow").exists())
        self.cli("export", source, "--root", self.root)
        prose, meta = self.companions()
        prose.write_text("Hand-edited companion.\n", encoding="utf-8")
        self.cli("check", source, "--root", self.root, code=1)
        self.cli("export", source, "--root", self.root)
        meta.unlink()
        self.cli("check", source, "--root", self.root, code=1)

    def test_paths_are_relative_to_cwd_and_constrained_by_root(self) -> None:
        nested = self.root / "nested"
        nested.mkdir()
        make_docx(nested / "essay.docx", paragraph("Nested prose."))
        self.cli("export", "essay.docx", "--root", self.root, cwd=nested)
        self.exported("nested/essay.docx")
        outside = self.root / "outside.docx"
        make_docx(outside, paragraph("Outside."))
        self.cli("export", outside, "--root", nested, code=2)

    def test_symlink_source_cannot_escape_root(self) -> None:
        nested = self.root / "restricted"
        nested.mkdir()
        make_docx(self.root / "outside.docx", paragraph("Outside."))
        try:
            (nested / "escape.docx").symlink_to(self.root / "outside.docx")
        except OSError:
            self.skipTest("symlink creation unavailable on this platform")
        self.cli("export", "escape.docx", "--root", nested, cwd=nested, code=2)
        self.assertFalse((nested / ".pilcrow").exists())

    def test_paths_through_an_alias_of_root_are_inside_root(self) -> None:
        # macOS spells temp directories as /var -> /private/var, and Windows as
        # 8.3 short names; --root is resolved, so the alias must still match.
        real = self.root / "real"
        real.mkdir()
        alias = self.root / "alias"
        try:
            alias.symlink_to(real, target_is_directory=True)
        except OSError:
            self.skipTest("symlink creation unavailable on this platform")
        make_docx(real / "essay.docx", paragraph("Aliased root."))
        self.cli("export", alias / "essay.docx", "--root", alias)
        self.cli("check", "alias/essay.docx", "--root", alias)
        self.assertIn(b"Aliased root.", (real / ".pilcrow/essay.docx.prose.md").read_bytes())
        # A symlink inside the root is still rejected when reached through the alias.
        make_docx(self.root / "outside.docx", paragraph("Outside."))
        (real / "escape.docx").symlink_to(self.root / "outside.docx")
        self.cli("export", alias / "escape.docx", "--root", alias, code=2)
        self.assertFalse((real / ".pilcrow/escape.docx.prose.md").exists())

    def test_unencodable_names_do_not_fail_export(self) -> None:
        # Windows pipes stdout through the ANSI code page, which lacks many letters,
        # with the surrogateescape error handler by default.
        make_docx(self.root / "İstanbul résumé.docx", paragraph("Encoded name."))
        for encoding in ("ascii:strict", "ascii:surrogateescape"):
            with self.subTest(encoding=encoding):
                result = self.cli("export", "İstanbul résumé.docx", env={"PYTHONIOENCODING": encoding})
                self.assertIn("\\u0130stanbul r\\xe9sum\\xe9.docx", result.stdout)
        self.assertIn(b"Encoded name.", self.exported("İstanbul résumé.docx")[0])

    def test_default_root_is_current_directory(self) -> None:
        make_docx(self.root / "essay.docx", paragraph("Default root."))
        self.cli("export", "essay.docx")
        self.exported()

    def test_git_discovery_handles_spaces_unicode_ignore_and_lock_files(self) -> None:
        self.init_git()
        (self.root / ".gitignore").write_text("ignored/\n", encoding="utf-8")
        paths = ("essay.docx", "nested with spaces/İstanbul résumé.docx", "ignored/tracked.docx")
        for relative in paths:
            make_docx(self.root / relative, paragraph(relative))
        self.git("add", "essay.docx", "nested with spaces/İstanbul résumé.docx")
        self.git("add", "-f", "ignored/tracked.docx")
        make_docx(self.root / "ignored/untracked.docx", paragraph("Ignored."))
        make_docx(self.root / "untracked.docx", paragraph("Included untracked."))
        make_docx(self.root / "~$essay.docx", paragraph("Office lock file."))
        self.cli("export", "--all", "--root", self.root)
        for relative in (*paths, "untracked.docx"):
            self.exported(relative)
        self.assertFalse(self.companions("ignored/untracked.docx")[0].exists())
        self.assertFalse(self.companions("~$essay.docx")[0].exists())
        self.cli("check", "--all", "--root", self.root)

    def test_all_discovers_under_root_outside_git(self) -> None:
        for relative in ("essay.docx", "nested/another document.docx"):
            make_docx(self.root / relative, paragraph(relative))
        (self.root / "unrelated.txt").write_text("Not a document.", encoding="utf-8")
        self.cli("export", "--all", "--root", self.root)
        self.exported()
        self.exported("nested/another document.docx")

    def link(self, path: Path, target: str | Path, folder: bool = False) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        try:
            path.symlink_to(target, target_is_directory=folder)
        except OSError:
            self.skipTest("symlink creation unavailable on this platform")
        if (self.root / ".git").exists():
            self.git("config", "core.symlinks", "true")  # Git for Windows may default to storing links as files

    def assert_links_skipped(self, *names: str) -> None:
        """export and check --all process essay.docx, write nothing for the links and note each one once."""
        notes = "".join(f"note: skipped {name}: symlinks are not followed\n" for name in names)
        for command in ("export", "check"):
            with self.subTest(command=command):
                result = self.cli(command, "--all", "--root", self.root)
                self.assertTrue(result.stderr.startswith(notes), result.stderr)
                self.assertEqual(result.stderr.count("note: "), len(names), result.stderr)
                self.assertIn(" essay.docx: ", result.stdout)
        self.exported()
        written = sorted(p.relative_to(self.root / ".pilcrow").as_posix()
                         for p in (self.root / ".pilcrow").rglob("*") if p.is_file())
        self.assertEqual(written, ["essay.docx.meta.json", "essay.docx.prose.md"])

    def test_all_skips_committed_docx_symlinks_with_a_note(self) -> None:
        self.init_git()
        make_docx(self.root / "essay.docx", paragraph("Real document."))
        self.link(self.root / "link.docx", "essay.docx")
        self.link(self.root / "out.docx", self.root.parent / "elsewhere.docx")  # dangling, outside the root
        self.git("add", "-A")
        self.git("commit", "-q", "-m", "links")
        self.assert_links_skipped("link.docx", "out.docx")
        # Named explicitly, a link is still an error.
        for command in ("export", "check"):
            result = self.cli(command, "link.docx", "--root", self.root, code=2)
            self.assertIn("symlink paths are not supported", result.stderr)
            self.assertNotIn("note: ", result.stderr)

    def test_all_skips_untracked_docx_symlinks_and_ones_under_a_linked_folder(self) -> None:
        self.init_git()
        make_docx(self.root / "essay.docx", paragraph("Real document."))
        make_docx(self.root / "folder" / "tracked.docx", paragraph("Tracked."))
        self.git("add", "-A")
        self.git("commit", "-q", "-m", "documents")
        self.link(self.root / "sub" / "l.docx", "../essay.docx")  # untracked, not ignored, in a subfolder
        # A tracked folder replaced by a link in the work tree: Git still lists the tracked path below it.
        (self.root / "folder" / "tracked.docx").unlink()
        (self.root / "folder").rmdir()
        (self.root / "real").mkdir()
        (self.root / "real" / "notes.txt").write_text("Not a document.", encoding="utf-8")
        self.link(self.root / "folder", "real", folder=True)
        self.assert_links_skipped("folder/tracked.docx", "sub/l.docx")

    def test_all_skips_docx_symlinks_outside_git(self) -> None:
        make_docx(self.root / "essay.docx", paragraph("Real document."))
        self.link(self.root / "link.docx", "essay.docx")
        self.link(self.root / "nested" / "dangling.docx", "missing.docx")
        (self.root / "folder").mkdir()
        self.link(self.root / "folder.docx", "folder", folder=True)  # a linked folder named like a document
        self.link(self.root / "linked", "nested", folder=True)  # other linked folders stay silently unwalked
        self.assert_links_skipped("folder.docx", "link.docx", "nested/dangling.docx")

    def test_deleted_source_reports_orphans_without_deleting_them(self) -> None:
        source = self.root / "essay.docx"
        make_docx(source, paragraph("Deleted later."))
        self.cli("export", source, "--root", self.root)
        before = self.exported()
        source.unlink()
        result = self.cli("check", "--all", "--root", self.root, code=1)
        self.assertIn("essay.docx", result.stdout + result.stderr)
        self.cli("export", "--all", "--root", self.root, code=1)
        self.assertEqual(self.exported(), before)

    def test_missing_unreadable_and_malformed_sources_are_errors(self) -> None:
        self.cli("export", "missing.docx", "--root", self.root, code=2)
        malformed = self.root / "malformed.docx"
        malformed.write_bytes(b"This is not a ZIP archive.")
        self.cli("export", malformed, "--root", self.root, code=2)
        with ZipFile(malformed, "w") as archive:
            archive.writestr("word/document.xml", "<broken>")
        self.cli("export", malformed, "--root", self.root, code=2)
        if os.name != "posix" or os.geteuid() == 0:
            return  # chmod cannot simulate denied access on Windows or as root
        unreadable = self.root / "unreadable.docx"
        make_docx(unreadable, paragraph("Cannot read."))
        unreadable.chmod(0)
        self.addCleanup(unreadable.chmod, 0o600)
        self.cli("export", unreadable, "--root", self.root, code=2)

    def test_dtd_and_entity_expansion_are_rejected(self) -> None:
        source = self.root / "essay.docx"
        with ZipFile(source, "w") as archive:
            archive.writestr(
                "word/document.xml",
                f'<!DOCTYPE w:document [<!ENTITY injected "untrusted expansion">]><w:document xmlns:w="{W}"><w:body><w:p><w:r><w:t>&injected;</w:t></w:r></w:p></w:body></w:document>',
            )
        self.cli("export", source, "--root", self.root, code=2)
        self.assertFalse(self.companions()[0].exists())

    def test_headings_lists_and_tables_are_readable(self) -> None:
        styles = f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>'
        numbering = (
            f'<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0">'
            '<w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/>'
            '</w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
        )
        body = paragraph("A section", '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>')
        body += paragraph("A list item", '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>')
        body += '<w:tbl><w:tr><w:tc>' + paragraph("Left cell") + '</w:tc><w:tc>' + paragraph("Right cell") + '</w:tc></w:tr></w:tbl>'
        relationships = f'<Relationship Id="styles" Type="{R}/styles" Target="styles.xml"/><Relationship Id="numbering" Type="{R}/numbering" Target="numbering.xml"/>'
        make_docx(self.root / "essay.docx", body, extra={"word/styles.xml": styles, "word/numbering.xml": numbering}, relationships=relationships)
        self.cli("export", "essay.docx", "--root", self.root)
        prose = self.exported()[0].decode("utf-8")
        self.assertIn("# A section", prose)
        self.assertRegex(prose, r"(?m)^\s*[-*+] A list item")
        self.assertIn("Left cell", prose)
        self.assertIn("Right cell", prose)
        self.assertLess(prose.index("A section"), prose.index("A list item"))
        self.assertLess(prose.index("Left cell"), prose.index("Right cell"))

    def write_lists(self, body: str, numbering_xml: str | None, *, extra: dict[str, str] | None = None,
                    relationships: str = "") -> None:
        parts = dict(extra or {})
        if numbering_xml is not None:
            parts["word/numbering.xml"] = numbering_xml
            relationships += NUMBERING_REL
        make_docx(self.root / "essay.docx", body, extra=parts, relationships=relationships)

    def exported_lists(self) -> list[dict[str, Any]]:
        lists: list[dict[str, Any]] = json.loads(self.exported()[1])["lists"]
        return lists

    def test_list_format_changes_within_a_marker_kind_are_stale_in_metadata_only(self) -> None:
        body = paragraph("Intro.") + list_item("First item.", "1") + list_item("Second item.", "1")

        def write(definition: str, overrides: str = "") -> None:
            self.write_lists(body, numbering(abstract_num("0", definition), num("1", "0", overrides)))

        write(level(fmt="bullet", text="•"))
        result = self.cli("export", "essay.docx")
        self.assertIn(LIST_NOTE, result.stderr)
        before = self.exported()
        self.assertEqual(self.exported_lists(), [
            {"list": 1, "part": "word/document.xml",
             "levels": [{"level": 0, "format": "bullet", "text": "•", "start": 1}]},
        ])
        self.assertIn(LIST_NOTE, json.loads(before[1])["warnings"])
        variants = [
            (level(fmt="decimal", text="%1."), "", {"format": "decimal", "text": "%1.", "start": 1}),
            (level(fmt="decimal", text="%1)"), "", {"format": "decimal", "text": "%1)", "start": 1}),
            (level(fmt="decimal", text="%1)", start="5"), "", {"format": "decimal", "text": "%1)", "start": 5}),
            (level(fmt="decimal", text="%1)", start="5"),
             '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="3"/></w:lvlOverride>',
             {"format": "decimal", "text": "%1)", "start": 3}),
            (level(fmt="decimal", text="%1)", start="5"),
             f'<w:lvlOverride w:ilvl="0">{level(fmt="lowerLetter", text="%1)", start="2")}</w:lvlOverride>',
             {"format": "lowerLetter", "text": "%1)", "start": 2}),
            (level(fmt="decimal", text="%1)", start=None), "", {"format": "decimal", "text": "%1)", "start": 0}),
        ]
        self.assertEqual(before[0], b"Intro.\n\n- First item.\n\n- Second item.\n")
        previous = before
        for definition, overrides, expected in variants:
            with self.subTest(expected=expected):
                write(definition, overrides)
                self.cli("check", "essay.docx", code=1)
                self.cli("export", "essay.docx")
                after = self.exported()
                # Prose shows only the marker kind (#113): no counter, start value, letter or level text.
                self.assertEqual(after[0], b"Intro.\n\n1. First item.\n\n1. Second item.\n",
                                 "numbered formats must not alter the prose beyond the marker kind")
                self.assertNotEqual(after[1], previous[1])
                self.assertEqual(self.exported_lists()[0]["levels"], [{"level": 0, **expected}])
                self.cli("check", "essay.docx")
                previous = after

    def test_style_associated_list_formats_make_metadata_stale(self) -> None:
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:styleId="BaseList">'
            '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr></w:style>'
            '<w:style w:type="paragraph" w:styleId="NestedList"><w:basedOn w:val="BaseList"/></w:style>'
            '<w:style w:type="paragraph" w:styleId="DerivedList"><w:basedOn w:val="NestedList"/></w:style>'
            '</w:styles>'
        )
        relationships = f'<Relationship Id="styles" Type="{R}/styles" Target="styles.xml"/>'
        for style in ("NestedList", "DerivedList"):
            for direct in ("", '<w:numPr><w:numId w:val="1"/></w:numPr>'):
                with self.subTest(style=style, direct=direct):
                    body = paragraph("Styled item.", f'<w:pPr><w:pStyle w:val="{style}"/>{direct}</w:pPr>')

                    def write(fmt: str, body: str = body) -> None:
                        # BaseList and NestedList both match ancestors; the nearer style selects level 1.
                        self.write_lists(body, numbering(abstract_num("0", level(0, style="BaseList"),
                                                                   level(1, fmt, style="NestedList")),
                                                         num("1", "0")),
                                         extra={"word/styles.xml": styles}, relationships=relationships)

                    write("bullet")
                    self.cli("export", "essay.docx")
                    before = self.exported()
                    self.assertEqual(before[0], b"- Styled item.\n",
                                     "the associated level is recorded in metadata; prose indentation is unchanged")
                    self.assertEqual(self.exported_lists()[0]["levels"], [
                        {"level": 1, "format": "bullet", "text": "•", "start": 1},
                    ])
                    write("decimal")
                    self.cli("check", "essay.docx", code=1)
                    self.cli("export", "essay.docx")
                    after = self.exported()
                    self.assertEqual(after[0], before[0])
                    self.assertNotEqual(after[1], before[1])
                    self.assertEqual(self.exported_lists()[0]["levels"][0]["format"], "decimal")

    def test_swapping_styles_associated_with_different_levels_is_stale(self) -> None:
        # Both styles share one numId and carry no ilvl, so prose and the used levels stay the same;
        # only which item takes which level's format changes.
        styles = f'<w:styles xmlns:w="{W}">' + "".join(
            f'<w:style w:type="paragraph" w:styleId="{style}">'
            '<w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>' for style in ("Bulleted", "Numbered")
        ) + "</w:styles>"
        relationships = f'<Relationship Id="styles" Type="{R}/styles" Target="styles.xml"/>'

        def write(*applied: str) -> None:
            body = "".join(paragraph(text, f'<w:pPr><w:pStyle w:val="{style}"/></w:pPr>')
                           for text, style in zip(("Alpha.", "Beta.", "Gamma."), applied, strict=True))
            self.write_lists(body, numbering(abstract_num("0", level(0, style="Bulleted"),
                                                          level(1, "decimal", "%2.", style="Numbered")),
                                             num("1", "0")),
                             extra={"word/styles.xml": styles}, relationships=relationships)

        def runs() -> list[dict[str, object]]:
            return [{"level": run["level"], "items": run["items"]} for run in json.loads(self.exported()[1])["list_runs"]]

        write("Bulleted", "Numbered", "Numbered")
        self.cli("export", "essay.docx")
        before = self.exported()
        self.assertEqual(before[0], b"- Alpha.\n\n1. Beta.\n\n1. Gamma.\n")
        self.assertEqual(runs(), [{"level": 0, "items": 1}, {"level": 1, "items": 2}])
        for applied in (("Numbered", "Bulleted", "Numbered"), ("Numbered", "Numbered", "Bulleted")):
            with self.subTest(applied=applied):
                write(*applied)
                self.cli("check", "essay.docx", code=1)
                self.cli("export", "essay.docx")
                after = self.exported()
                # The marker follows each item's level (#113); the indentation does not.
                markers = {"Bulleted": "-", "Numbered": "1."}
                self.assertEqual(after[0].decode("utf-8"), "\n\n".join(
                    f"{markers[style]} {text}" for text, style in zip(("Alpha.", "Beta.", "Gamma."), applied,
                                                                     strict=True)) + "\n")
                self.assertEqual(json.loads(after[1])["lists"], json.loads(before[1])["lists"])
                self.assertNotEqual(after[1], before[1])
                write("Bulleted", "Numbered", "Numbered")
                self.cli("export", "essay.docx")
                self.assertEqual(self.exported(), before)

    def test_style_associations_follow_level_overrides(self) -> None:
        # A w:lvl inside w:lvlOverride replaces the abstract level, its w:pStyle association included.
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:styleId="Clause">'
            '<w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style></w:styles>'
        )
        relationships = f'<Relationship Id="styles" Type="{R}/styles" Target="styles.xml"/>'
        body = paragraph("Clause item.", '<w:pPr><w:pStyle w:val="Clause"/></w:pPr>')

        def override(ilvl: int, content: str) -> str:
            return f'<w:lvlOverride w:ilvl="{ilvl}">{content}</w:lvlOverride>'

        cases = {
            # The association exists only on the override of level 1.
            "override only": (abstract_num("0", level(0), level(1, "decimal", "%2.")),
                              lambda fmt: override(1, level(1, fmt, "%2.", style="Clause"))),
            # The override of level 0 drops the abstract association; the override of level 1 adds one.
            "moved by overrides": (abstract_num("0", level(0, style="Clause"), level(1, "decimal", "%2.")),
                                   lambda fmt: override(0, level(0)) + override(1, level(1, fmt, "%2.", style="Clause"))),
            # An override without w:lvl leaves the abstract level, and its association, in place.
            "start override keeps it": (abstract_num("0", level(0), level(1, "decimal", "%2.", style="Clause")),
                                        lambda fmt: override(1, '<w:startOverride w:val="1"/>')
                                        + override(2, level(2, fmt, "%3."))),
        }
        for name, (abstract, overrides) in cases.items():
            with self.subTest(name):
                def write(fmt: str, abstract: str = abstract, overrides: Any = overrides) -> None:
                    self.write_lists(body, numbering(abstract, num("1", "0", overrides(fmt))),
                                     extra={"word/styles.xml": styles}, relationships=relationships)

                write("lowerRoman")
                self.cli("export", "essay.docx")
                before = self.exported()
                self.assertEqual(before[0], b"1. Clause item.\n")
                recorded = self.exported_lists()[0]["levels"]
                self.assertEqual([entry["level"] for entry in recorded], [1])
                write("upperRoman")
                if name == "start override keeps it":
                    # Level 2 is unused, so its format is not recorded.
                    self.assertEqual(recorded[0]["format"], "decimal")
                    self.cli("check", "essay.docx")
                    continue
                self.assertEqual(recorded[0]["format"], "lowerRoman")
                self.cli("check", "essay.docx", code=1)
                self.cli("export", "essay.docx")
                after = self.exported()
                self.assertEqual(after[0], before[0])
                self.assertEqual(self.exported_lists()[0]["levels"][0]["format"], "upperRoman")

    def test_direct_list_level_overrides_style_association(self) -> None:
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:styleId="NestedList">'
            '<w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style></w:styles>'
        )
        relationships = f'<Relationship Id="styles" Type="{R}/styles" Target="styles.xml"/>'
        body = paragraph("Explicit item.", '<w:pPr><w:pStyle w:val="NestedList"/>'
                         '<w:numPr><w:ilvl w:val="0"/></w:numPr></w:pPr>')

        def write(fmt: str) -> None:
            self.write_lists(body, numbering(abstract_num("0", level(0), level(1, fmt, style="NestedList")),
                                             num("1", "0")),
                             extra={"word/styles.xml": styles}, relationships=relationships)

        write("bullet")
        self.cli("export", "essay.docx")
        before = self.exported()
        self.assertEqual(before[0], b"- Explicit item.\n")
        self.assertEqual(self.exported_lists()[0]["levels"][0]["level"], 0)
        write("decimal")
        self.cli("check", "essay.docx")
        self.cli("export", "essay.docx")
        self.assertEqual(self.exported(), before, "unused style-associated level must not churn metadata")

    def test_style_resolution_for_metadata_leaves_list_prose_unchanged(self) -> None:
        # Prose follows the nearest numPr alone, as it did before list metadata was recorded.
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:styleId="NestedList">'
            '<w:pPr><w:numPr><w:ilvl w:val="2"/><w:numId w:val="1"/></w:numPr></w:pPr></w:style>'
            '<w:style w:type="paragraph" w:styleId="NoList">'
            '<w:pPr><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr></w:style></w:styles>'
        )
        relationships = f'<Relationship Id="styles" Type="{R}/styles" Target="styles.xml"/>'
        body = (
            # The style's own ilvl indents the prose; the level associated with the style is recorded.
            paragraph("Styled item.", '<w:pPr><w:pStyle w:val="NestedList"/></w:pPr>')
            # Own numPr with only ilvl while the style switches numbering off: a prose item, no list entry.
            + paragraph("Unnumbered by style.", '<w:pPr><w:pStyle w:val="NoList"/><w:numPr><w:ilvl w:val="1"/></w:numPr></w:pPr>')
        )
        self.write_lists(body, numbering(abstract_num("0", level(0), level(1, "decimal", "%2.", style="NestedList"),
                                                      level(2, "lowerRoman", "%3.")),
                                         num("1", "0")),
                         extra={"word/styles.xml": styles}, relationships=relationships)
        self.cli("export", "essay.docx")
        prose, meta = self.exported()
        # The marker follows the recorded level (#113): the style-associated decimal level 1.
        self.assertEqual(prose, b"    1. Styled item.\n\n  - Unnumbered by style.\n")
        self.assertEqual(self.exported_lists(), [
            {"list": 1, "part": "word/document.xml",
             "levels": [{"level": 1, "format": "decimal", "text": "%2.", "start": 1}]},
        ])
        self.assertEqual(json.loads(meta)["list_runs"],
                         [{"list": 1, "part": "word/document.xml", "level": 1, "items": 1}])

    def test_equivalent_start_spellings_do_not_churn_and_changed_starts_are_stale(self) -> None:
        body = list_item("Item.", "1")

        def write(start: str, override: str | None = None) -> None:
            overrides = "" if override is None else (
                f'<w:lvlOverride w:ilvl="0"><w:startOverride w:val="{override}"/></w:lvlOverride>')
            self.write_lists(body, numbering(abstract_num("0", level(0, "decimal", "%1.", start=start)),
                                             num("1", "0", overrides)))

        write("1")
        self.cli("export", "essay.docx")
        before = self.exported()
        # A sign, leading zeroes and surrounding whitespace are valid xsd:integer spellings.
        for start, override in (("+1", None), ("01", None), ("+001", None), (" 1 ", None), ("0" * 5000 + "1", None),
                                ("9", "+1"), ("9", "001")):
            with self.subTest(start=start[-8:], override=override):
                write(start, override)
                self.cli("check", "essay.docx")
                self.cli("export", "essay.docx")
                self.assertEqual(self.exported(), before)
        previous = 1
        steps: list[tuple[str, str | None, int]] = [
            ("+5", None, 5), ("05", None, 5), ("1", "+3", 3), ("1", "+7", 7), ("1", "007", 7),
            ("-05", None, -5), ("-5", None, -5), ("-0", None, 0), ("+", None, 0), ("+-1", None, 0),
            ("1" + "0" * 10, None, 0), ("0" * 20 + "9" * 10, None, 9999999999),
        ]
        for start, override, expected in steps:
            with self.subTest(start=start, override=override):
                write(start, override)
                self.cli("check", "essay.docx", code=1 if expected != previous else 0)
                self.cli("export", "essay.docx")
                self.assertEqual(self.exported()[0], before[0])
                self.assertEqual(self.exported_lists()[0]["levels"][0]["start"], expected)
                previous = expected

    def test_equivalent_level_and_id_spellings_resolve_the_same_definitions(self) -> None:
        def write(*, ilvl: str = "1", num_id: str = "1", defined_num: str = "1", abstract_ref: str = "0",
                  defined_level: str = "1", override_level: str = "1") -> None:
            body = paragraph("Item.", f'<w:pPr><w:numPr><w:ilvl w:val="{ilvl}"/><w:numId w:val="{num_id}"/></w:numPr></w:pPr>')
            definition = f'<w:lvl w:ilvl="{defined_level}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%2."/></w:lvl>'
            override = f'<w:lvlOverride w:ilvl="{override_level}"><w:startOverride w:val="4"/></w:lvlOverride>'
            self.write_lists(body, numbering(abstract_num("0", level(0), definition), num(defined_num, abstract_ref, override)))

        write()
        result = self.cli("export", "essay.docx")
        self.assertNotIn(UNKNOWN_LIST_NOTE, result.stderr)
        before = self.exported()
        resolved = [{"list": 1, "part": "word/document.xml",
                     "levels": [{"level": 1, "format": "decimal", "text": "%2.", "start": 4}]}]
        self.assertEqual(self.exported_lists(), resolved)
        variants: list[dict[str, str]] = [
            {"ilvl": "01"}, {"num_id": "01"}, {"num_id": "+1"}, {"defined_num": "+01"}, {"abstract_ref": "+0"},
            {"abstract_ref": "00"}, {"defined_level": "01"}, {"defined_level": "+1"}, {"override_level": "+01"},
        ]
        for variant in variants:
            with self.subTest(variant=variant):
                write(**variant)
                self.cli("check", "essay.docx")
                self.cli("export", "essay.docx")
                self.assertEqual(self.exported(), before)
        # Prose indentation is not re-read here: only the recorded level follows the signed spelling.
        write(ilvl="+1")
        self.cli("export", "essay.docx")
        self.assertEqual(self.exported_lists(), resolved)

    def test_renumbered_ids_and_unused_definitions_do_not_churn(self) -> None:
        body = list_item("Bullet.", "1") + list_item("Nested.", "1", ilvl=1) + list_item("Numbered.", "2")
        self.write_lists(body, numbering(
            abstract_num("0", level(0), level(1, "bullet", "o")),
            abstract_num("1", level(0, "decimal", "%1.")),
            num("1", "0"), num("2", "1"),
        ))
        self.cli("export", "essay.docx")
        before = self.exported()
        self.assertEqual([entry["list"] for entry in self.exported_lists()], [1, 2])
        renumbered = list_item("Bullet.", "12") + list_item("Nested.", "12", ilvl=1) + list_item("Numbered.", "4")
        # New IDs, reordered definitions, an unused list, and a changed level no item uses.
        self.write_lists(renumbered, numbering(
            abstract_num("9", level(0, "decimal", "%1.")),
            abstract_num("7", level(0), level(1, "bullet", "o"), level(2, "upperRoman", "%3:", "8")),
            abstract_num("3", level(0, "lowerLetter", "%1)")),
            num("4", "9"), num("5", "3"), num("12", "7"),
        ))
        self.cli("check", "essay.docx")
        self.cli("export", "essay.docx")
        self.assertEqual(self.exported(), before)

    def test_list_ordinals_follow_first_use_across_parts(self) -> None:
        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:styleId="ListBullet"><w:name w:val="List Bullet"/>'
            '<w:pPr><w:numPr><w:numId w:val="3"/></w:numPr></w:pPr></w:style></w:styles>'
        )
        extra = {
            "word/styles.xml": styles,
            "word/header1.xml": f'<w:hdr xmlns:w="{W}">{list_item("Header item.", "7")}{list_item("Header only.", "5")}</w:hdr>',
        }
        relationships = (
            f'<Relationship Id="styles" Type="{R}/styles" Target="styles.xml"/>'
            f'<Relationship Id="headerRef" Type="{R}/header" Target="header1.xml"/>'
        )
        body = (
            list_item("Second list first.", "7", ilvl=2)
            + paragraph("Styled item.", '<w:pPr><w:pStyle w:val="ListBullet"/></w:pPr>')
            # Own numPr with only ilvl: numId comes from the style.
            + paragraph("Styled sub-item.", '<w:pPr><w:pStyle w:val="ListBullet"/><w:numPr><w:ilvl w:val="1"/></w:numPr></w:pPr>')
            + list_item("Back to the first.", "7")
            + paragraph("", '<w:pPr><w:numPr><w:numId w:val="9"/></w:numPr></w:pPr>')  # empty: not rendered
            + '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>'
        )
        self.write_lists(body, numbering(
            abstract_num("0", level(0, "decimal", "%1."), level(2, "lowerRoman", "%3.")),
            abstract_num("1", level(0), level(1, "bullet", "o")),
            # Its own abstract numbering: a w:num that shared 1 without overrides would continue list 2.
            abstract_num("2", level(0)),
            num("3", "1"), num("5", "2"), num("7", "0"), num("9", "1"),
        ), extra=extra, relationships=relationships)
        self.cli("export", "essay.docx")
        self.assertEqual(self.exported_lists(), [
            {"list": 1, "part": "word/document.xml", "levels": [
                {"level": 0, "format": "decimal", "text": "%1.", "start": 1},
                {"level": 2, "format": "lowerRoman", "text": "%3.", "start": 1},
            ]},
            {"list": 2, "part": "word/document.xml", "levels": [
                {"level": 0, "format": "bullet", "text": "•", "start": 1},
                {"level": 1, "format": "bullet", "text": "o", "start": 1},
            ]},
            {"list": 3, "part": "header",
             "levels": [{"level": 0, "format": "bullet", "text": "•", "start": 1}]},
        ])
        self.assertNotIn("word/numbering.xml", self.exported()[1].decode("utf-8"))
        self.assertEqual(json.loads(self.exported()[1])["list_runs"], [
            {"list": 1, "part": "word/document.xml", "level": 2, "items": 1},
            {"list": 2, "part": "word/document.xml", "level": 0, "items": 1},
            {"list": 2, "part": "word/document.xml", "level": 1, "items": 1},
            {"list": 1, "part": "word/document.xml", "level": 0, "items": 1},
            {"list": 1, "part": "header", "level": 0, "items": 1},
            {"list": 3, "part": "header", "level": 0, "items": 1},
        ])

    def test_list_in_a_text_box_counts_after_its_anchoring_item(self) -> None:
        outer = list_item("Anchor item.", "4").replace("</w:r></w:p>", f"</w:r><w:r>{modern_text_box(list_item('Boxed item.', '2'))}</w:r></w:p>")
        self.write_lists(outer, numbering(abstract_num("0", level(0)), abstract_num("1", level(0, "decimal", "%1.")),
                                          num("2", "1"), num("4", "0")))
        self.cli("export", "essay.docx")
        prose = self.exported()[0].decode("utf-8")
        self.assertLess(prose.index("Anchor item."), prose.index("Boxed item."))
        self.assertEqual([entry["levels"][0]["format"] for entry in self.exported_lists()], ["bullet", "decimal"])

    def test_moving_an_item_between_existing_lists_is_stale(self) -> None:
        definitions = numbering(abstract_num("0", level(0)), abstract_num("1", level(0, "decimal", "%1.")),
                                num("1", "0"), num("2", "1"))

        def write(*ids: str) -> None:
            texts = ("Alpha.", "Beta.", "Gamma.", "Delta.")
            body = paragraph("Intro.") + "".join(list_item(text, num_id) for text, num_id in zip(texts, ids, strict=True))
            self.write_lists(body, definitions)

        write("1", "2", "1", "2")
        self.cli("export", "essay.docx")
        before = self.exported()
        self.assertEqual(json.loads(before[1])["list_runs"], [
            {"list": 1, "part": "word/document.xml", "level": 0, "items": 1},
            {"list": 2, "part": "word/document.xml", "level": 0, "items": 1},
            {"list": 1, "part": "word/document.xml", "level": 0, "items": 1},
            {"list": 2, "part": "word/document.xml", "level": 0, "items": 1},
        ])
        self.assertEqual(before[0], b"Intro.\n\n- Alpha.\n\n1. Beta.\n\n- Gamma.\n\n1. Delta.\n")
        for ids in (("1", "2", "2", "2"), ("1", "2", "2", "1")):
            with self.subTest(ids=ids):
                write(*ids)
                self.cli("check", "essay.docx", code=1)
                self.cli("export", "essay.docx")
                # Each moved item's marker follows its new list (#113); nothing else in prose moves.
                markers = {"1": "-", "2": "1."}
                self.assertEqual(self.exported()[0].decode("utf-8"), "Intro.\n\n" + "\n\n".join(
                    f"{markers[num_id]} {text}" for text, num_id in zip(("Alpha.", "Beta.", "Gamma.", "Delta."), ids,
                                                                       strict=True)) + "\n")
                write("1", "2", "1", "2")
                self.cli("export", "essay.docx")
                self.assertEqual(self.exported(), before)

    def write_numbered(self, name: str, items: list[tuple[str, str, int]], *definitions: str,
                       between: dict[int, str] | None = None) -> Path:
        """A DOCX of ``items`` (text, numId, ilvl), with a plain paragraph before item ``i`` for each ``between`` entry."""
        body = paragraph("Intro.") + "".join((paragraph((between or {})[i]) if i in (between or {}) else "")
                                             + list_item(text, num_id, ilvl) for i, (text, num_id, ilvl) in enumerate(items))
        path = self.root / name
        make_docx(path, body, extra={"word/numbering.xml": numbering(*definitions)}, relationships=NUMBERING_REL)
        return path

    def list_signature(self, path: Path) -> str:
        from pilcrow.extract import extract

        meta = json.loads(extract(path).outputs()[".meta.json"])
        return json.dumps({"lists": meta["lists"], "list_runs": meta["list_runs"]}, sort_keys=True)

    # A numbered list whose second level reads 4.1., restarted later, as Word writes it: one w:num
    # per list, with a startOverride on every level the restart sets.
    OUTLINE = (level(0, "decimal", "%1.", "4"), level(1, "decimal", "%1.%2."))
    OUTLINE_ITEMS = [(f"Item {i}.", "1", i % 2) for i in range(6)] + [("Restarted.", "2", 0), ("Restarted two.", "2", 1)]

    def write_outline(self, name: str = "word.docx") -> Path:
        return self.write_numbered(
            name, self.OUTLINE_ITEMS, abstract_num("0", *self.OUTLINE),
            num("1", "0", '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="4"/></w:lvlOverride>'
                          '<w:lvlOverride w:ilvl="1"><w:startOverride w:val="1"/></w:lvlOverride>'),
            num("2", "0", '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>'),
            between={6: "Middle."})

    def test_libreoffice_numbering_rewrites_keep_the_lists(self) -> None:
        # What LibreOffice 26.2 writes for write_outline on a save without edits (#174): new IDs, a
        # copy of the abstract numbering, the list's first item alone in a w:num that keeps its
        # startOverride, the others in one without overrides (the redundant level 1 override is
        # dropped), and the restarted list's second item back in that override-free w:num, where
        # Word continues the restarted count.
        word = self.write_outline()
        items = [(text, "4" if i == 0 else "5" if i == 6 else "1", ilvl)
                 for i, (text, _, ilvl) in enumerate(self.OUTLINE_ITEMS)]
        resaved = self.write_numbered(
            "resaved.docx", items, abstract_num("1", *self.OUTLINE), abstract_num("2", *self.OUTLINE),
            num("1", "1"), num("2", "2"),
            num("4", "1", '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="4"/></w:lvlOverride>'),
            num("5", "1", '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>'),
            between={6: "Middle."})
        self.assertEqual(self.list_signature(resaved), self.list_signature(word))
        self.assertEqual(json.loads(self.list_signature(word))["list_runs"], [
            {"list": 1, "part": "word/document.xml", "level": i % 2, "items": 1} for i in range(6)
        ] + [{"list": 2, "part": "word/document.xml", "level": 0, "items": 1},
             {"list": 2, "part": "word/document.xml", "level": 1, "items": 1}])
        result = self.cli("review", word, resaved)
        self.assertIn("Prose: no changes", result.stdout)
        self.assertNotIn("Lists:", result.stdout)
        # Returning to an earlier restart-bearing w:num after another w:num restarted the abstract
        # numbering continues the current instance (1., 5., 6., 7.), matching LibreOffice's rewrite.
        returned = self.write_numbered(
            "returned.docx", [("A.", "1", 0), ("B.", "2", 0), ("C.", "1", 0), ("D.", "1", 0)],
            abstract_num("0", level(0, "decimal", "%1.")),
            num("1", "0", '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>'),
            num("2", "0", '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride>'))
        returned_saved = self.write_numbered(
            "returned_saved.docx", [("A.", "4", 0), ("B.", "5", 0), ("C.", "1", 0), ("D.", "1", 0)],
            abstract_num("1", level(0, "decimal", "%1.")), num("1", "1"),
            num("4", "1", '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>'),
            num("5", "1", '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride>'))
        self.assertEqual(self.list_signature(returned_saved), self.list_signature(returned))

    @unittest.skipIf(shutil.which("soffice") is None, "needs LibreOffice (soffice)")
    def test_a_libreoffice_round_trip_keeps_the_lists(self) -> None:
        docs = {
            "outline": self.write_outline(),
            "returned numId": self.write_numbered(
                "returned.docx", [("A.", "1", 0), ("B.", "2", 0), ("C.", "1", 0), ("D.", "1", 0)],
                abstract_num("0", level(0, "decimal", "%1.")),
                num("1", "0", '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>'),
                num("2", "0", '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="5"/></w:lvlOverride>')),
            "level-1 then level-0 overrides": self.write_numbered(
                "lvl1_first.docx", [("Sub.", "1", 1), ("Parent.", "1", 0)],
                abstract_num("0", level(0, "decimal", "%1."), level(1, "decimal", "%1.%2.")),
                num("1", "0", '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>'
                              '<w:lvlOverride w:ilvl="1"><w:startOverride w:val="1"/></w:lvlOverride>')),
        }
        out = self.root / "out"
        env = {**os.environ, "PYTHONPATH": str(PROJECT / "src")}
        for label, doc in docs.items():
            with self.subTest(label):
                subprocess.run(["soffice", f"-env:UserInstallation={(self.root / 'profile').as_uri()}", "--headless",
                                "--convert-to", "docx", "--outdir", str(out), str(doc)],
                               capture_output=True, timeout=180, check=True)
                result = subprocess.run([sys.executable, "-m", "pilcrow", "review", str(doc), str(out / doc.name)],
                                        capture_output=True, text=True, timeout=60, cwd=self.root, env=env)
                self.assertIn("Prose: no changes", result.stdout, result.stderr)
                self.assertNotIn("Lists:", result.stdout)

    def test_list_changes_a_reader_sees_stay_stale(self) -> None:
        def definitions(*, start: str = "1", bullet: tuple[str, str] = ("bullet", "•"), sub: str = "%1.%2.",
                        paren: str = "%1.%2)") -> tuple[str, ...]:
            return (abstract_num("0", level(0, "decimal", "%1.", start), level(1, "decimal", sub)),
                    abstract_num("1", level(0, *bullet)),
                    abstract_num("2", level(0, "decimal", "%1.")),
                    num("1", "0"), num("2", "0", '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>'),
                    num("3", "1"), num("4", "2"),
                    num("5", "0", f'<w:lvlOverride w:ilvl="1">{level(1, "decimal", paren)}</w:lvlOverride>'))

        base = [("One.", "1", 0), ("Two.", "1", 0), ("Bullet.", "3", 0), ("Three.", "1", 0),
                # A later w:num replaces level 1; the plain item after it shows the abstract level 1.
                ("Paren.", "5", 1), ("After paren.", "1", 1)]

        def moved(index: int, num_id: str | None = None, ilvl: int | None = None) -> list[tuple[str, str, int]]:
            items = list(base)
            text, old_num, old_level = items[index]
            items[index] = (text, num_id or old_num, old_level if ilvl is None else ilvl)
            return items

        restarted = moved(3, "2")
        # A w:num whose level-0 startOverride has not taken effect yet (first used at level 1)
        # still restarts when used at level 0, whereas continuing num 1 does not.
        deferred = [("One.", "1", 0), ("Two.", "1", 0), ("Three.", "1", 0), ("Four.", "1", 0),
                    ("Sub.", "2", 1), ("Last.", "2", 0)]
        continued = [*deferred[:-1], ("Last.", "1", 0)]
        # Adding a level-1 startOverride when the list starts at level 1 consumes the restart on
        # level 1 instead of level 0, changing the parent item from 1. to 2.
        lvl1_first = [("Sub.", "1", 1), ("Parent.", "1", 0)]
        lvl0_only = (abstract_num("0", level(0, "decimal", "%1."), level(1, "decimal", "%1.%2.")),
                     num("1", "0", '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>'))
        lvl0_and_1 = (abstract_num("0", level(0, "decimal", "%1."), level(1, "decimal", "%1.%2.")),
                      num("1", "0", '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>'
                                    '<w:lvlOverride w:ilvl="1"><w:startOverride w:val="1"/></w:lvlOverride>'))
        cases = {
            "restart numbering": (base, definitions(), restarted, definitions()),
            "continue numbering": (restarted, definitions(), base, definitions()),
            "deferred level-0 restart vs continue": (deferred, definitions(), continued, definitions()),
            "level-1 override added before level-0": (lvl1_first, lvl0_only, lvl1_first, lvl0_and_1),
            "start value": (base, definitions(), base, definitions(start="3")),
            "bullet to number": (base, definitions(), base, definitions(bullet=("decimal", "%1."))),
            "level text in a later w:num's override": (base, definitions(), base, definitions(paren="%1.%2]")),
            "level text only the item after that w:num shows": (base, definitions(), base, definitions(sub="%1-%2")),
            "another abstract numbering": (base, definitions(), moved(1, "4"), definitions()),
            "another level": (base, definitions(), moved(1, ilvl=1), definitions()),
        }
        for label, (old_items, old_definitions, new_items, new_definitions) in cases.items():
            with self.subTest(label):
                old = self.write_numbered("old.docx", old_items, *old_definitions)
                new = self.write_numbered("new.docx", new_items, *new_definitions)
                self.assertNotEqual(self.list_signature(old), self.list_signature(new))
                shutil.copyfile(old, self.root / "essay.docx")
                self.cli("export", "essay.docx")
                shutil.copyfile(new, self.root / "essay.docx")
                self.cli("check", "essay.docx", code=1)
                self.assertIn("Lists:", self.cli("review", old, new, code=1).stdout)

    def test_w_nums_without_overrides_on_one_abstract_numbering_are_one_list(self) -> None:
        definitions = (abstract_num("0", level(0, "decimal", "%1.")), num("1", "0"), num("2", "0"))
        old = self.write_numbered("old.docx", [("One.", "1", 0), ("Two.", "1", 0), ("Three.", "1", 0)], *definitions)
        new = self.write_numbered("new.docx", [("One.", "1", 0), ("Two.", "2", 0), ("Three.", "1", 0)], *definitions)
        self.assertEqual(self.list_signature(new), self.list_signature(old))
        self.assertEqual(json.loads(self.list_signature(new))["list_runs"],
                         [{"list": 1, "part": "word/document.xml", "level": 0, "items": 3}])
        result = self.cli("review", old, new)
        self.assertIn("Prose: no changes", result.stdout)
        self.assertNotIn("Lists:", result.stdout)

    def test_custom_formats_notes_cells_and_odd_values(self) -> None:
        def custom(pattern: str) -> str:
            return (
                f'<w:lvl w:ilvl="0"><w:start w:val="1"/><mc:AlternateContent xmlns:mc="{MC}">'
                f'<mc:Choice Requires="w14"><w:numFmt w:val="custom" w:format="{pattern}"/></mc:Choice>'
                '<mc:Fallback><w:numFmt w:val="decimal"/></mc:Fallback></mc:AlternateContent>'
                '<w:lvlText w:val="%1."/></w:lvl>'
            )

        styles = (
            f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:styleId="NoList"><w:name w:val="No List"/>'
            '<w:pPr><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr></w:style></w:styles>'
        )
        extra = {
            "word/styles.xml": styles,
            "word/footnotes.xml": f'<w:footnotes xmlns:w="{W}"><w:footnote w:id="1">{list_item("Noted item.", "3")}</w:footnote></w:footnotes>',
        }
        relationships = (
            f'<Relationship Id="styles" Type="{R}/styles" Target="styles.xml"/>'
            f'<Relationship Id="footnotes" Type="{R}/footnotes" Target="footnotes.xml"/>'
        )
        body = (
            '<w:tbl><w:tr><w:tc>' + list_item("Cell item.", "1") + '</w:tc></w:tr></w:tbl>'
            + paragraph("Unnumbered by style.", '<w:pPr><w:pStyle w:val="NoList"/><w:numPr><w:ilvl w:val="0"/></w:numPr></w:pPr>')
            + list_item("Odd start.", "2")
            + '<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'
        )

        def write(pattern: str) -> None:
            self.write_lists(body, numbering(
                abstract_num("0", custom(pattern)),
                abstract_num("1", level(0, "decimal", "%1.", start="9" * 5000)),
                abstract_num("2", level(0, "upperLetter", "%1.", start="two")),
                num("1", "0"), num("2", "1"), num("3", "2"),
            ), extra=extra, relationships=relationships)

        write("001, 002, 003, ...")
        result = self.cli("export", "essay.docx")
        self.assertNotIn(UNKNOWN_LIST_NOTE, result.stderr)
        self.assertEqual(self.exported_lists(), [
            {"list": 1, "part": "word/document.xml",
             "levels": [{"level": 0, "format": "custom: 001, 002, 003, ...", "text": "%1.", "start": 1}]},
            {"list": 2, "part": "word/document.xml",
             "levels": [{"level": 0, "format": "decimal", "text": "%1.", "start": 0}]},
            {"list": 3, "part": "word/footnotes.xml",
             "levels": [{"level": 0, "format": "upperLetter", "text": "%1.", "start": 0}]},
        ])
        write("01, 02, 03, ...")
        self.cli("check", "essay.docx", code=1)

    def test_numbering_part_without_a_relationship_is_unrendered(self) -> None:
        make_docx(self.root / "essay.docx", list_item("Item.", "1"),
                  extra={"word/numbering.xml": numbering(abstract_num("0", level(0)), num("1", "0"))})
        result = self.cli("export", "essay.docx")
        self.assertIn("Unrendered package part: word/numbering.xml", result.stderr)
        self.assertIn(UNKNOWN_LIST_NOTE, result.stderr)

    def unrendered_parts(self, extra: dict[str, str], relationships: str = "") -> list[str]:
        """Export a one-paragraph document with ``extra`` parts; the parts it warns are unrendered."""
        make_docx(self.root / "essay.docx", paragraph("Hello."), extra=extra, relationships=relationships)
        self.cli("export", "essay.docx")
        prose, meta = self.exported()
        self.assertEqual(prose, b"Hello.\n")
        prefix, suffix = "Unrendered package part: ", "; changes to its content are not compared."
        warned = [wn for wn in json.loads(meta)["warnings"] if wn.startswith(prefix)]
        for warning in warned:
            self.assertTrue(warning.endswith(suffix), warning)
        return sorted(wn.removeprefix(prefix).removesuffix(suffix) for wn in warned)

    def test_package_parts_without_document_content_are_not_warned(self) -> None:
        # Word writes these into nearly every document: Word 2010's copy of the styles, comment
        # authors' identities, an empty bibliography store, and a glossary's support parts.
        microsoft = "http://schemas.microsoft.com/office"
        support = {name: f"<{name}/>" for name in ("settings", "webSettings", "fontTable", "styles", "stylesWithEffects")}
        glossary_rels = "".join(rel(f"g{name}", name, f"{name}.xml") for name in support) + rel("gtheme", "theme", "theme/theme1.xml")
        props_rels = f'<Relationships xmlns="{PKG_R}">{rel("props", "customXmlProps", "itemProps1.xml")}</Relationships>'
        parts = {
            "word/stylesWithEffects.xml": f'<w:styles xmlns:w="{W}"/>',
            "word/people.xml": f'<w15:people xmlns:w15="{microsoft}/word/2012/wordml"/>',
            "word/glossary/document.xml": f'<w:glossaryDocument xmlns:w="{W}"><w:docParts/></w:glossaryDocument>',
            "word/glossary/_rels/document.xml.rels": f'<Relationships xmlns="{PKG_R}">{glossary_rels}</Relationships>',
            "word/glossary/theme/theme1.xml": "<theme/>",
            **{f"word/glossary/{name}.xml": xml for name, xml in support.items()},
            "customXml/item1.xml": ('<b:Sources xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography" '
                                    'SelectedStyle="\\APASixthEditionOfficeOnline.xsl" StyleName="APA"/>'),
            "customXml/itemProps1.xml": '<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>',
            "customXml/_rels/item1.xml.rels": props_rels,
        }
        related = (f'<Relationship Id="swe" Type="{microsoft}/2007/relationships/stylesWithEffects" Target="stylesWithEffects.xml"/>'
                   f'<Relationship Id="people" Type="{microsoft}/2011/relationships/people" Target="people.xml"/>'
                   + rel("glossary", "glossaryDocument", "glossary/document.xml")
                   + rel("custom", "customXml", "../customXml/item1.xml"))
        # Found by relationship, and by part name where Word's usual relationships are missing.
        for relationships in (related, ""):
            with self.subTest(related=bool(relationships)):
                self.assertEqual(self.unrendered_parts(parts, relationships), ["word/glossary/document.xml"])
        # Parts found by relationship are quiet under any name; the glossary document still warns.
        renamed = {"word/swe.xml": parts["word/stylesWithEffects.xml"], "word/glossary/document.xml": parts["word/glossary/document.xml"],
                   "word/glossary/_rels/document.xml.rels": f'<Relationships xmlns="{PKG_R}">{rel("s", "styles", "glossaryStyles.xml")}</Relationships>',
                   "word/glossary/glossaryStyles.xml": "<styles/>"}
        relationships = (f'<Relationship Id="swe" Type="{microsoft}/2007/relationships/stylesWithEffects" Target="swe.xml"/>'
                         + rel("glossary", "glossaryDocument", "glossary/document.xml"))
        self.assertEqual(self.unrendered_parts(renamed, relationships), ["word/glossary/document.xml"])

    def test_customxml_items_that_may_hold_content_still_warn(self) -> None:
        bibliography = "http://schemas.openxmlformats.org/officeDocument/2006/bibliography"
        props_rels = f'<Relationships xmlns="{PKG_R}">{rel("props", "customXmlProps", "itemProps1.xml")}</Relationships>'
        source = "<b:Source><b:Tag>Ada43</b:Tag><b:SourceType>Book</b:SourceType><b:Title>Notes</b:Title></b:Source>"
        items = {
            "a filled bibliography": f'<b:Sources xmlns:b="{bibliography}">{source}</b:Sources>',
            "another data store": '<p:properties xmlns:p="http://schemas.microsoft.com/office/2006/metadata/properties"/>',
            "a Sources root in another namespace": '<b:Sources xmlns:b="urn:example:sources"/>',
            "an unparseable store": f'<b:Sources xmlns:b="{bibliography}">',
        }
        for case, item in items.items():
            with self.subTest(case=case):
                extra = {"customXml/item1.xml": item, "customXml/_rels/item1.xml.rels": props_rels,
                         "customXml/itemProps1.xml": "<ds:datastoreItem xmlns:ds='urn:example:ds'/>"}
                self.assertEqual(self.unrendered_parts(extra), ["customXml/item1.xml", "customXml/itemProps1.xml"])
        # An empty bibliography store's item properties are quiet only through its relationship.
        unrelated = {"customXml/item1.xml": f'<b:Sources xmlns:b="{bibliography}"/>', "customXml/itemProps2.xml": "<props/>"}
        self.assertEqual(self.unrendered_parts(unrelated), ["customXml/itemProps2.xml"])
        # Other parts Word does not render keep warning.
        kept = {"word/customizations.xml": "<customizations/>", "word/vbaProject.bin": "macros",
                "word/activeX/activeX1.xml": "<ax/>", "word/ink/ink1.xml": "<ink/>", "word/media/image1.png": "png"}
        self.assertEqual(self.unrendered_parts(kept), sorted(kept))

    def test_unresolvable_lists_are_unknown_with_a_warning(self) -> None:
        unknown = {"level": 0, "format": "unknown", "text": "", "start": 0}
        cases = {
            "no numbering part": (list_item("Item.", "1"), None),
            "unknown numId": (list_item("Item.", "8"), numbering(abstract_num("0", level(0)), num("1", "0"))),
            "unknown abstractNum": (list_item("Item.", "1"), numbering(abstract_num("0", level(0)), num("1", "6"))),
            "unknown level": (list_item("Item.", "1", ilvl=3), numbering(abstract_num("0", level(0)), num("1", "0"))),
            "numStyleLink": (list_item("Item.", "1"), numbering(
                '<w:abstractNum w:abstractNumId="0"><w:numStyleLink w:val="Bullets"/></w:abstractNum>', num("1", "0"))),
        }
        for name, (body, numbering_xml) in cases.items():
            with self.subTest(name):
                self.write_lists(body, numbering_xml)
                result = self.cli("export", "essay.docx")
                self.assertIn(UNKNOWN_LIST_NOTE, result.stderr)
                level_no = 3 if name == "unknown level" else 0
                self.assertEqual(self.exported_lists(), [
                    {"list": 1, "part": "word/document.xml", "levels": [{**unknown, "level": level_no}]},
                ])
        self.write_lists(list_item("Item.", "1"), None, relationships=NUMBERING_REL)
        self.cli("export", "essay.docx", code=2)

    def test_documents_without_lists_record_an_empty_array(self) -> None:
        self.write_lists(paragraph("Plain prose."), None)
        self.cli("export", "essay.docx")
        self.assertEqual(self.exported_lists(), [])
        self.assertEqual(json.loads(self.exported()[1])["list_runs"], [])
        removed = paragraph("No longer a list.", '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr></w:pPr>')
        self.write_lists(removed, numbering(abstract_num("0", level(0)), num("1", "0")))
        result = self.cli("export", "essay.docx")
        self.assertEqual(self.exported_lists(), [])
        self.assertNotIn(LIST_NOTE, result.stderr)
        self.assertNotIn("numbering.xml", result.stderr)

    def test_notes_headers_and_footers_are_exported(self) -> None:
        extra = {
            "word/header1.xml": f'<w:hdr xmlns:w="{W}">{paragraph("Header words.")}</w:hdr>',
            "word/footer1.xml": f'<w:ftr xmlns:w="{W}">{paragraph("Footer words.")}</w:ftr>',
            "word/footnotes.xml": f'<w:footnotes xmlns:w="{W}"><w:footnote w:id="1">{paragraph("Footnote words.")}</w:footnote></w:footnotes>',
            "word/endnotes.xml": f'<w:endnotes xmlns:w="{W}"><w:endnote w:id="2">{paragraph("Endnote words.")}</w:endnote></w:endnotes>',
        }
        relationships = (
            f'<Relationship Id="headerRef" Type="{R}/header" Target="header1.xml"/>'
            f'<Relationship Id="footerRef" Type="{R}/footer" Target="footer1.xml"/>'
            f'<Relationship Id="footnotes" Type="{R}/footnotes" Target="footnotes.xml"/>'
            f'<Relationship Id="endnotes" Type="{R}/endnotes" Target="endnotes.xml"/>'
        )
        body = paragraph("Body words.") + '<w:p><w:r><w:footnoteReference w:id="1"/><w:endnoteReference w:id="2"/></w:r></w:p>'
        body += '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/><w:footerReference w:type="default" r:id="footerRef"/></w:sectPr>'
        make_docx(self.root / "essay.docx", body, extra=extra, relationships=relationships)
        self.cli("export", "essay.docx", "--root", self.root)
        prose = self.exported()[0].decode("utf-8")
        for text in ("Body words.", "Header words.", "Footer words.", "Footnote words.", "Endnote words."):
            self.assertIn(text, prose)

    def test_accepted_tracked_changes_and_review_metadata(self) -> None:
        body = paragraph("Unchanged.") + (
            '<w:p><w:ins w:id="1" w:author="Ada" w:date="2024-01-02T03:04:05Z"><w:r><w:t>Inserted words.</w:t></w:r></w:ins>'
            '<w:del w:id="2" w:author="Ben" w:date="2024-01-03T03:04:05Z"><w:r><w:delText>Deleted words.</w:delText></w:r></w:del>'
            '<w:moveTo w:id="3" w:author="Cara"><w:r><w:t>Moved here.</w:t></w:r></w:moveTo>'
            '<w:moveFrom w:id="4" w:author="Dan"><w:r><w:delText>Moved away.</w:delText></w:r></w:moveFrom></w:p>'
        )
        make_docx(self.root / "essay.docx", body)
        self.cli("export", "essay.docx", "--root", self.root)
        prose_bytes, meta_bytes = self.exported()
        prose, meta = prose_bytes.decode("utf-8"), meta_bytes.decode("utf-8")
        self.assertIn("Inserted words.", prose)
        self.assertIn("Moved here.", prose)
        self.assertNotIn("Deleted words.", prose)
        self.assertNotIn("Moved away.", prose)
        for text in ("Inserted words.", "Deleted words.", "Moved here.", "Moved away.", "Ada", "Ben", "Cara", "Dan"):
            self.assertIn(text, meta)
        self.assertEqual({item["kind"] for item in json.loads(meta)["review"]}, {"ins", "del", "moveTo", "moveFrom"})
        self.assertNotIn("2024-01-", meta)

    def test_review_dates_are_ignored_but_author_changes_are_stale(self) -> None:
        source = self.root / "essay.docx"

        def write_review(author: str, date: str) -> None:
            make_docx(source, f'<w:p><w:ins w:id="5" w:author="{author}" w:date="{date}"><w:r><w:t>Reviewed prose.</w:t></w:r></w:ins></w:p>')

        write_review("Ada", "2024-01-02T03:04:05Z")
        self.cli("export", source, "--root", self.root)
        before = self.exported()
        write_review("Ada", "2030-12-31T23:59:59Z")
        self.cli("check", source, "--root", self.root)
        self.cli("export", source, "--root", self.root)
        self.assertEqual(before, self.exported())
        write_review("Grace", "2030-12-31T23:59:59Z")
        self.cli("check", source, "--root", self.root, code=1)
        self.cli("export", source, "--root", self.root)
        after = self.exported()
        self.assertEqual(before[0], after[0])
        self.assertNotEqual(before[1], after[1])

    def test_saved_field_display_is_prose_and_instruction_changes_are_stale(self) -> None:
        source = self.root / "essay.docx"

        def write_field(identifier: str) -> None:
            body = (
                '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                f'<w:r><w:instrText xml:space="preserve"> ADDIN ZOTERO_ITEM CSL_CITATION {identifier} </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
                '<w:r><w:t>(Smith, 2024)</w:t></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
            )
            make_docx(source, body)

        write_field("citation-one")
        result = self.cli("export", source, "--root", self.root)
        self.assertRegex(result.stdout + result.stderr, r"(?i)field|saved display|zotero")
        before = self.exported()
        self.assertIn(b"(Smith, 2024)", before[0])
        self.assertNotIn(b"ADDIN ZOTERO_ITEM", before[0])
        write_field("citation-two")
        self.cli("check", source, "--root", self.root, code=1)
        self.cli("export", source, "--root", self.root)
        after = self.exported()
        self.assertEqual(before[0], after[0])
        self.assertNotEqual(before[1], after[1])

    def export_form(self, body: str, **options: Any) -> dict[str, Any]:
        source = self.root / "essay.docx"
        make_docx(source, body, **options)
        self.cli("export", source, "--root", self.root)
        meta: dict[str, Any] = json.loads(self.exported()[1])
        return meta

    def test_toggling_a_form_checkbox_changes_prose_and_metadata(self) -> None:
        source = self.root / "essay.docx"
        meta = self.export_form(f"<w:p>{run('The Tenant may sublet: ')}{checkbox('0')}</w:p>")
        self.assertEqual(meta["fields"], [checkbox_entry(False)])
        self.assertIn(FORM_FIELD_NOTE, meta["warnings"])
        before = self.exported()
        self.assertEqual(before[0], "The Tenant may sublet: \u2610\n".encode())
        make_docx(source, f"<w:p>{run('The Tenant may sublet: ')}{checkbox('1')}</w:p>")
        self.cli("check", source, "--root", self.root, code=1)
        self.cli("export", source, "--root", self.root)
        after = self.exported()
        self.assertEqual(after[0], "The Tenant may sublet: \u2612\n".encode())
        self.assertEqual(json.loads(after[1])["fields"], [checkbox_entry(True)])

    def test_checkbox_state_follows_checked_then_default(self) -> None:
        cases = [
            (checkbox("1", "0"), True), (checkbox("0", "1"), False), (checkbox("", "0"), True),
            (checkbox("true", None), True), (checkbox("off", None), False),
            (checkbox(None, "1"), True), (checkbox(None, "0"), False), (checkbox(None, ""), True),
            (checkbox(None, None), False), (checkbox("0", name=None), False),
        ]
        for xml, checked in cases:
            with self.subTest(xml=xml):
                meta = self.export_form(f"<w:p>{xml}</w:p>")
                self.assertEqual(meta["fields"][0]["form"]["checked"], checked)
        self.assertNotIn("name", meta["fields"][0]["form"])
        # w:default is the state when w:checked is absent, so changing it is stale too.
        source = self.root / "essay.docx"
        make_docx(source, f"<w:p>{checkbox(None, '1')}</w:p>")
        self.cli("check", source, "--root", self.root, code=1)

    def test_form_fields_renamed_as_libreoffice_names_them_keep_companions_fresh(self) -> None:
        # LibreOffice names unnamed form fields and renames duplicates on save (#184).
        def form(*names: str | None) -> str:
            boxes = [checkbox(state, name=name) for state, name in zip(("0", "1", "1"), names[:3], strict=True)]
            return "".join(f"<w:p>{box}</w:p>" for box in boxes) + (
                f"<w:p>{dropdown('Yes', 'No', result='1', name=names[3])}</w:p>")

        source = self.root / "essay.docx"
        self.export_form(form(None, "Onay7", "Onay7", None))
        before = self.exported()
        make_docx(source, form("Bookmark", "Onay7", "Onay7 Copy 1", "Bookmark Copy 1"))
        self.cli("check", source, "--root", self.root)
        self.cli("export", source, "--root", self.root)
        self.assertEqual(before, self.exported())

    def test_choosing_another_dropdown_entry_changes_prose_and_metadata(self) -> None:
        source = self.root / "essay.docx"
        meta = self.export_form(f"<w:p>{run('Sublet allowed: ')}{dropdown('Yes', 'No', result='0')}</w:p>")
        self.assertEqual(meta["fields"][0]["form"], dropdown_form(["Yes", "No"], "Yes"))
        self.assertIn(FORM_FIELD_NOTE, meta["warnings"])
        before = self.exported()
        self.assertEqual(before[0], b"Sublet allowed: Yes\n")
        make_docx(source, f"<w:p>{run('Sublet allowed: ')}{dropdown('Yes', 'No', result='1')}</w:p>")
        self.cli("check", source, "--root", self.root, code=1)
        self.cli("export", source, "--root", self.root)
        after = self.exported()
        self.assertEqual(after[0], b"Sublet allowed: No\n")
        self.assertEqual(json.loads(after[1])["fields"][0]["form"], dropdown_form(["Yes", "No"], "No"))
        # Changing the entries, even with the same selection, is stale too.
        make_docx(source, f"<w:p>{run('Sublet allowed: ')}{dropdown('Yes', 'No', 'Maybe', result='1')}</w:p>")
        self.cli("check", source, "--root", self.root, code=1)

    def test_dropdown_selection_is_null_when_it_names_no_entry(self) -> None:
        cases = [
            (dropdown("Yes", "No", result=None), "Yes"),  # no w:result: the default entry, 0
            (dropdown("Yes", "No", result=None, default="1"), "No"),  # no w:result: w:default
            (dropdown("Yes", "No", result="1", default="0"), "No"),  # w:result wins over w:default
            (dropdown("Yes", "No", result="+01"), "No"),
            (dropdown("Yes", "No", result="2"), None),
            (dropdown("Yes", "No", result="-1"), None),
            (dropdown("Yes", "No", result="first"), None),
            (dropdown("Yes", "No", result="99999999999999999999"), None),
            (dropdown("Yes", "No", result=None, default="5"), None),
            (dropdown(result=None), None),
            (dropdown(result="0"), None),
        ]
        for xml, selected in cases:
            with self.subTest(xml=xml):
                form = self.export_form(f"<w:p>{xml}</w:p>")["fields"][0]["form"]
                self.assertEqual(form["selected"], selected)
        self.assertEqual(form["entries"], [])

    def test_form_field_save_churn_keeps_companions_byte_identical(self) -> None:
        source = self.root / "essay.docx"
        self.export_form(f"<w:p>{checkbox('1')}{dropdown('Yes', 'No', result='1')}</w:p>")
        before = self.exported()
        # Reordered w:ffData children, an instruction split across runs, rsid attributes,
        # proofing marks and a bookmark between the field's runs.
        reordered = checkbox("1", rsid="00AB12CD").replace(
            '<w:name w:val="Check1"/><w:enabled/><w:calcOnExit w:val="0"/>',
            '<w:calcOnExit w:val="0"/><w:enabled/><w:name w:val="Check1"/>')
        reordered = reordered.replace(
            '<w:checkBox><w:sizeAuto/><w:default w:val="0"/><w:checked w:val="1"/></w:checkBox>',
            '<w:checkBox><w:checked w:val="1"/><w:default w:val="0"/><w:sizeAuto/></w:checkBox>')
        split = dropdown("Yes", "No", result="1").replace(
            '<w:r><w:instrText xml:space="preserve"> FORMDROPDOWN </w:instrText></w:r>',
            '<w:r><w:instrText xml:space="preserve"> FORM</w:instrText></w:r><w:proofErr w:type="spellStart"/>'
            '<w:bookmarkStart w:id="3" w:name="Drop1"/>'
            '<w:r w:rsidR="0011AA22"><w:instrText>DROPDOWN </w:instrText></w:r>')
        split = split.replace('<w:result w:val="1"/><w:listEntry', '<w:listEntry').replace(
            '<w:listEntry w:val="No"/>', '<w:listEntry w:val="No"/><w:result w:val="1"/>')
        self.assertNotEqual(split, dropdown("Yes", "No", result="1"))
        make_docx(source, f'<w:p w:rsidR="00AB12CD">{reordered}{split}</w:p>', churn=True)
        self.cli("check", source, "--root", self.root)
        self.cli("export", source, "--root", self.root)
        self.assertEqual(before, self.exported())

    def test_fields_without_form_data_keep_their_metadata(self) -> None:
        # Pins the metadata of ordinary fields (a PAGE field and a Zotero citation): it must not
        # change, so documents without legacy form fields keep their companions.
        body = (
            '<w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>3</w:t></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
            '<w:p><w:fldSimple w:instr=" ADDIN ZOTERO_ITEM CSL_CITATION {} "><w:r><w:t>(Smith, 2024)</w:t></w:r>'
            '</w:fldSimple></w:p>'
        )
        meta = self.export_form(body)
        expected = {
            "schema": 1, "view": "accept-insertions-omit-deletions", "coverage": "partial-prose",
            "warnings": [
                "Fields use saved display text, which can be stale; codes are fingerprinted, not evaluated (including Zotero).",
                "Formatting and page layout are not compared; unchanged prose is not an identical document.",
                VOLATILE_FIELD_NOTE,
            ],
            "review": [], "hyperlinks": [], "lists": [], "list_runs": [], "images": [],
            "fields": [
                {"command": "PAGE", "sha256": hashlib.sha256(b"PAGE").hexdigest(), "part": "word/document.xml"},
                {"command": "ADDIN", "sha256": hashlib.sha256(b"ADDIN ZOTERO_ITEM CSL_CITATION {}").hexdigest(),
                 "part": "word/document.xml"},
            ],
        }
        self.assertEqual(meta, expected)
        self.assertEqual(self.exported()[1], (json.dumps(expected, ensure_ascii=False, indent=2,
                                                         sort_keys=True) + "\n").encode("utf-8"))

    def test_form_fields_in_other_stories_and_tracked_changes(self) -> None:
        extra = {
            "word/header1.xml": f'<w:hdr xmlns:w="{W}"><w:p>{checkbox("1", name="InHeader")}</w:p></w:hdr>',
            "word/footnotes.xml": (f'<w:footnotes xmlns:w="{W}"><w:footnote w:id="1"><w:p>{checkbox("0", name="InNote")}'
                                   '</w:p></w:footnote></w:footnotes>'),
        }
        relationships = (f'<Relationship Id="headerRef" Type="{R}/header" Target="header1.xml"/>'
                         f'<Relationship Id="footnotes" Type="{R}/footnotes" Target="footnotes.xml"/>')
        boxed = f"<w:p>{checkbox('1', name='InBox')}</w:p>"
        body = (anchored("Boxed:", modern_text_box(boxed))
                + f'<w:p><w:ins w:id="1" w:author="Ben">{checkbox("1", name="Inserted")}</w:ins></w:p>'
                + f'<w:p>{run("Kept.")}<w:del w:id="2" w:author="Ben">{checkbox("1", name="Deleted")}</w:del></w:p>'
                + '<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'
                + '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>')
        meta = self.export_form(body, extra=extra, relationships=relationships)
        # Like every field, one inside a tracked deletion is not recorded; an insertion's is.
        self.assertEqual(meta["fields"], [
            checkbox_entry(True), checkbox_entry(True),
            checkbox_entry(False, "word/footnotes.xml"), checkbox_entry(True, "header"),
        ])

    def test_recorded_form_data_no_longer_warns_but_text_inputs_still_do(self) -> None:
        behaviour = ('<w:entryMacro w:val="Go"/><w:exitMacro w:val="Done"/><w:helpText w:type="text" w:val="Help"/>'
                     '<w:statusText w:type="text" w:val="Status"/>')
        text_input = form_field("FORMTEXT", '<w:textInput><w:type w:val="number"/><w:default w:val="0"/>'
                                '<w:maxLength w:val="4"/><w:format w:val="0"/></w:textInput>', "1200", name="Rent")
        body = (f"<w:p>{checkbox('1', '0').replace('<w:enabled/>', '<w:enabled/>' + behaviour)}"
                f"{dropdown('Yes', 'No', result='1', default='0')}</w:p><w:p>{run('Rent: ')}{text_input}</w:p>")
        meta = self.export_form(body)
        unsupported = sorted(w for w in meta["warnings"] if w.startswith("Unsupported Word construct"))
        self.assertEqual(unsupported, [f"Unsupported Word construct {name}; its semantics are not fully compared."
                                       for name in ("default", "format", "maxLength", "textInput", "type")])
        # The text input's value is prose; it records no form state.
        self.assertIn(b"Rent: 1200", self.exported()[0])
        self.assertNotIn("form", meta["fields"][2])
        self.assertEqual([f.get("form", {}).get("type") for f in meta["fields"]], ["checkbox", "dropdown", None])

    def test_nested_field_results_in_a_field_code_are_not_prose(self) -> None:
        # Word shows only the outer field's result; the inner PAGE and NUMPAGES results are code.
        source = self.root / "essay.docx"
        make_docx(source, f'<w:p>{run("Terms apply. ")}{continued("1", "3")}</w:p>')
        self.cli("export", source, "--root", self.root)
        before = self.exported()
        self.assertEqual(before[0], b"Terms apply.\nContinued on next page\n")
        self.assertEqual(json.loads(before[1])["fields"], [
            field_entry("PAGE"), field_entry("NUMPAGES"), field_entry('IF < "Continued on next page" ""')])
        # Word refreshing the inner results changes nothing a reader sees: companions stay byte-identical.
        make_docx(source, f'<w:p>{run("Terms apply. ")}{continued("2", "4")}</w:p>')
        self.cli("check", source, "--root", self.root)
        self.cli("export", source, "--root", self.root)
        self.assertEqual(before, self.exported())

    def test_review_ignores_nested_field_results_but_not_the_outer_result_or_codes(self) -> None:
        old, new = self.root / "old.docx", self.root / "new.docx"
        make_docx(old, f'<w:p>{run("Terms apply. ")}{continued("1", "3")}</w:p>')
        make_docx(new, f'<w:p>{run("Terms apply. ")}{continued("2", "4")}</w:p>')
        result = self.cli("review", old, new)
        self.assertIn("Prose: no changes", result.stdout)
        self.assertNotIn("Continued", result.stdout)
        # The outer field's displayed result is prose, so changing it is a prose change.
        make_docx(new, f'<w:p>{run("Terms apply. ")}{continued("2", "4", display="")}</w:p>')
        result = self.cli("review", old, new, code=1)
        self.assertIn("-Continued on next page", result.stdout)
        # Skip the Review header line, whose temporary directory name can contain "13".
        self.assertNotIn("13", result.stdout.split("\n", 1)[1])

    def test_changing_a_nested_field_code_is_stale_through_fields(self) -> None:
        source = self.root / "essay.docx"
        make_docx(source, f'<w:p>{run("Terms apply. ")}{continued()}</w:p>')
        self.cli("export", source, "--root", self.root)
        before = self.exported()
        make_docx(source, f'<w:p>{run("Terms apply. ")}{continued(command="SECTIONPAGES")}</w:p>')
        self.cli("check", source, "--root", self.root, code=1)
        self.cli("export", source, "--root", self.root)
        after = self.exported()
        self.assertEqual(before[0], after[0])
        self.assertEqual(json.loads(after[1])["fields"][0], field_entry("SECTIONPAGES"))

    def test_hyperlink_target_changes_are_metadata_changes(self) -> None:
        body = '<w:p><w:hyperlink r:id="link"><w:r><w:t>Visible link label</w:t></w:r></w:hyperlink></w:p>'
        source = self.root / "essay.docx"

        def write_link(target: str) -> None:
            make_docx(source, body, relationships=f'<Relationship Id="link" Type="{R}/hyperlink" Target="{target}" TargetMode="External"/>')

        write_link("https://example.invalid/first")
        self.cli("export", source, "--root", self.root)
        before = self.exported()
        self.assertIn(b"https://example.invalid/first", before[1])
        write_link("https://example.invalid/second")
        self.cli("check", source, "--root", self.root, code=1)
        self.cli("export", source, "--root", self.root)
        after = self.exported()
        self.assertEqual(before[0], after[0])
        self.assertNotEqual(before[1], after[1])
        self.assertIn(b"https://example.invalid/second", after[1])

    def test_known_drawing_omission_warns_but_export_succeeds(self) -> None:
        body = paragraph("Surrounding prose.") + '<w:p><w:r><w:drawing/></w:r></w:p>'
        make_docx(self.root / "essay.docx", body)
        result = self.cli("export", "essay.docx", "--root", self.root)
        self.assertRegex(result.stdout + result.stderr, r"(?i)drawing")
        self.assertIn(b"Surrounding prose.", self.exported()[0])
        self.cli("check", "essay.docx", "--root", self.root)


    def export_text_box(self, body: str, **options: Any) -> tuple[str, dict[str, Any]]:
        make_docx(self.root / "essay.docx", body, **options)
        self.cli("export", "essay.docx")
        prose, meta = self.exported()
        return prose.decode("utf-8"), json.loads(meta)

    def assert_only_text_box_warning(self, meta: dict[str, Any], *extra: str) -> None:
        self.assertEqual(meta["warnings"], sorted([
            "Formatting and page layout are not compared; unchanged prose is not an identical document.",
            TEXT_BOX_NOTE, *extra,
        ]))

    def test_modern_text_box_text_is_rendered_once_after_its_anchor(self) -> None:
        body = paragraph("Before.") + anchored("Anchor text.", modern_text_box(paragraph("Boxed sentence. Second one."))) + paragraph("After.")
        prose, meta = self.export_text_box(body)
        self.assertEqual(prose, "Before.\n\nAnchor text.\n\n[Text box]\n\nBoxed sentence.\nSecond one.\n\n[/Text box]\n\nAfter.\n")
        # One small, stable warning set rather than one per DrawingML/VML element.
        self.assert_only_text_box_warning(meta)

    def test_vml_text_box_is_rendered_like_a_modern_one(self) -> None:
        body = paragraph("Before.") + anchored("Anchor text.", vml_text_box(paragraph("Boxed sentence. Second one."))) + paragraph("After.")
        prose, meta = self.export_text_box(body)
        self.assertEqual(prose, "Before.\n\nAnchor text.\n\n[Text box]\n\nBoxed sentence.\nSecond one.\n\n[/Text box]\n\nAfter.\n")
        self.assert_only_text_box_warning(meta)

    def test_choice_copy_is_preferred_and_fallback_used_only_without_one(self) -> None:
        body = anchored("", modern_text_box(paragraph("Choice copy."), fallback=paragraph("Fallback copy.")))
        prose, _ = self.export_text_box(body)
        self.assertIn("Choice copy.", prose)
        self.assertNotIn("Fallback copy.", prose)
        # A Choice holding only a picture defers to the Fallback text box.
        picture = f'<w:drawing><wp:inline xmlns:wp="{WP}"><a:graphic xmlns:a="{A}"><a:graphicData uri="{PIC}"><pic:pic xmlns:pic="{PIC}"/></a:graphicData></a:graphic></wp:inline></w:drawing>'
        alternate = f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="wps">{picture}</mc:Choice><mc:Fallback>{vml_text_box(paragraph("Fallback copy."))}</mc:Fallback></mc:AlternateContent>'
        prose, meta = self.export_text_box(anchored("", alternate))
        self.assertEqual(prose, "[Text box]\n\nFallback copy.\n\n[/Text box]\n")
        self.assert_only_text_box_warning(meta)

    def test_text_box_edit_is_stale_until_exported_again(self) -> None:
        source = self.root / "essay.docx"
        make_docx(source, anchored("Stable anchor.", modern_text_box(paragraph("Original callout."))))
        self.cli("export", "essay.docx")
        before = self.exported()
        make_docx(source, anchored("Stable anchor.", modern_text_box(paragraph("Revised callout."))))
        self.cli("check", "essay.docx", code=1)
        self.assertEqual(self.exported(), before, "check must not regenerate stale files")
        self.cli("export", "essay.docx")
        after = self.exported()
        self.assertEqual(after[0], before[0].replace(b"Original callout.", b"Revised callout."))
        self.cli("check", "essay.docx")

    def test_tracked_changes_in_a_text_box_are_reviewed_once(self) -> None:
        content = (
            '<w:p><w:ins w:id="1" w:author="Ada"><w:r><w:t>Inserted words.</w:t></w:r></w:ins>'
            '<w:del w:id="2" w:author="Ben"><w:r><w:delText>Deleted words.</w:delText></w:r></w:del></w:p>'
        )
        body = f'<w:p><w:ins w:id="3" w:author="Cara"><w:r>{modern_text_box(content)}</w:r></w:ins></w:p>'
        prose, meta = self.export_text_box(body)
        self.assertEqual(prose, "[Text box]\n\nInserted words.\n\n[/Text box]\n")
        review = [(item["kind"], item["author"], item["text"]) for item in meta["review"]]
        self.assertEqual(review, [
            ("ins", "Cara", "Inserted words.Deleted words."),
            ("ins", "Ada", "Inserted words."),
            ("del", "Ben", "Deleted words."),
        ])

    def test_text_boxes_in_cells_headers_and_nested_boxes(self) -> None:
        inner = modern_text_box(paragraph("Inner box."))
        outer = modern_text_box(paragraph("Outer box.") + anchored("Outer anchor.", inner))
        body = '<w:tbl><w:tr><w:tc>' + anchored("Cell anchor.", modern_text_box(paragraph("Cell box."))) + '</w:tc></w:tr></w:tbl>'
        body += anchored("Body anchor.", outer) + anchored("Two boxes.", modern_text_box(paragraph("First.")) + vml_text_box(paragraph("Second.")))
        body += '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>'
        header = f'<w:hdr xmlns:w="{W}" xmlns:r="{R}">{anchored("Header anchor.", vml_text_box(paragraph("Header box.")))}</w:hdr>'
        prose, meta = self.export_text_box(
            body, extra={"word/header1.xml": header},
            relationships=f'<Relationship Id="headerRef" Type="{R}/header" Target="header1.xml"/>',
        )
        self.assertIn("[Cell]\n\nCell anchor.\n\n[Text box]\n\nCell box.\n\n[/Text box]\n\n[/Row]", prose)
        self.assertIn(
            "Body anchor.\n\n[Text box]\n\nOuter box.\n\nOuter anchor.\n\n[Text box]\n\nInner box.\n\n[/Text box]\n\n[/Text box]",
            prose,
        )
        self.assertIn("Two boxes.\n\n[Text box]\n\nFirst.\n\n[/Text box]\n\n[Text box]\n\nSecond.\n\n[/Text box]", prose)
        self.assertIn("[Header]\n\nHeader anchor.\n\n[Text box]\n\nHeader box.\n\n[/Text box]\n\n[/Header]\n\n[Table]", prose)
        for text in ("Cell box.", "Outer box.", "Inner box.", "First.", "Second.", "Header box."):
            self.assertEqual(prose.count(text), 1, text)
        self.assertEqual(prose.count("[Text box]"), prose.count("[/Text box]"))
        self.assertNotIn("Unsupported", prose)
        self.assert_only_text_box_warning(meta, HEADER_FOOTER_NOTE)

    def test_shapes_without_text_keep_placeholders(self) -> None:
        picture = f'<w:drawing><wp:inline xmlns:wp="{WP}"><a:graphic xmlns:a="{A}"><a:graphicData uri="{PIC}"><pic:pic xmlns:pic="{PIC}"/></a:graphicData></a:graphic></wp:inline></w:drawing>'
        prose, meta = self.export_text_box(anchored("Picture anchor.", picture))
        self.assertEqual(prose, "Picture anchor.[Unsupported drawing]\n")
        self.assertIn("Unsupported drawing: content is not rendered in prose; inspect the DOCX in Word.", meta["warnings"])
        self.assertNotIn(TEXT_BOX_NOTE, meta["warnings"])
        # A picture grouped with a text box is still reported; the text box text is shown.
        prose, meta = self.export_text_box(anchored("Group anchor.", modern_text_box(paragraph("Grouped box."), picture=True)))
        self.assertEqual(prose, "Group anchor.[Unsupported drawing]\n\n[Text box]\n\nGrouped box.\n\n[/Text box]\n")
        self.assertIn("Unsupported drawing: content is not rendered in prose; inspect the DOCX in Word.", meta["warnings"])
        self.assertIn(TEXT_BOX_NOTE, meta["warnings"])

    def test_block_level_alternate_content_is_rendered_once(self) -> None:
        choice = anchored("Choice anchor.", drawing_text_box(paragraph("Choice box.")))
        fallback = anchored("Fallback anchor.", vml_text_box(paragraph("Fallback box.")))
        body = paragraph("Before.") + f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="wps">{choice}</mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>'
        prose, meta = self.export_text_box(body)
        self.assertEqual(prose, "Before.\n\nChoice anchor.\n\n[Text box]\n\nChoice box.\n\n[/Text box]\n")
        self.assert_only_text_box_warning(meta)

    def test_grouped_picture_in_a_compatibility_wrapper_keeps_its_placeholder(self) -> None:
        picture = f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="pic"><pic:pic xmlns:pic="{PIC}"/></mc:Choice><mc:Fallback/></mc:AlternateContent>'
        shape = drawing_text_box(paragraph("Grouped box.")).replace("</wps:wsp>", "</wps:wsp>" + picture)
        prose, meta = self.export_text_box(anchored("Group anchor.", shape))
        self.assertEqual(prose, "Group anchor.[Unsupported drawing]\n\n[Text box]\n\nGrouped box.\n\n[/Text box]\n")
        self.assertIn("Unsupported drawing: content is not rendered in prose; inspect the DOCX in Word.", meta["warnings"])

    def export_images(self, body: str, **options: Any) -> tuple[str, dict[str, Any], str]:
        make_docx(self.root / "essay.docx", body, **options)
        result = self.cli("export", "essay.docx")
        prose, meta = self.exported()
        return prose.decode("utf-8"), json.loads(meta), result.stderr

    def test_image_swaps_change_their_picture_line_and_renames_do_not(self) -> None:
        body = paragraph("Caption above.") + anchored("Figure:", picture("rId5"))

        def write(name: str, data: str, rid: str = "rId5") -> None:
            make_docx(self.root / "essay.docx", body.replace("rId5", rid),
                      extra={f"word/media/{name}": data}, relationships=image_rel(rid, f"media/{name}"))

        write("image1.png", "first picture bytes")
        self.cli("export", "essay.docx")
        before = self.exported()
        meta = json.loads(before[1])
        self.assertEqual(before[0].decode("utf-8"), f"Caption above.\n\nFigure:[Image {short_hash('first picture bytes')}]\n")
        self.assertEqual(meta["images"], [image_entry("first picture bytes")])
        self.assertIn(IMAGE_NOTE, meta["warnings"])
        self.assertFalse([wn for wn in meta["warnings"] if "Unrendered package part" in wn], meta["warnings"])
        self.assertNotIn(b"image1.png", before[1], "media file names churn on save and are not recorded")
        write("image1.png", "second picture bytes")
        self.cli("check", "essay.docx", code=1)
        self.cli("export", "essay.docx")
        after = self.exported()
        # An image swap changes only its picture line's hash (#132).
        self.assertEqual(after[0].decode("utf-8"), f"Caption above.\n\nFigure:[Image {short_hash('second picture bytes')}]\n")
        changed = json.loads(after[1])
        self.assertEqual(changed["images"], [image_entry("second picture bytes")])
        self.assertEqual({k: v for k, v in changed.items() if k != "images"},
                         {k: v for k, v in meta.items() if k != "images"})
        # Word renumbers media parts and relationship IDs on save; identical bytes stay fresh.
        write("image7.png", "second picture bytes", rid="rId12")
        self.cli("check", "essay.docx")

    def test_images_in_headers_notes_text_boxes_and_vml_are_recorded_in_order(self) -> None:
        header = f'<w:hdr xmlns:w="{W}" xmlns:r="{R}">{anchored("Logo:", picture("logo"))}</w:hdr>'
        footnotes = (f'<w:footnotes xmlns:w="{W}" xmlns:r="{R}"><w:footnote w:id="1">'
                     f'{anchored("Note figure:", picture("noteImage"))}</w:footnote></w:footnotes>')
        boxed = paragraph("Boxed caption.") + anchored("", picture("boxed"))
        # A compatibility wrapper with no text box: only the mc:Choice copy is recorded.
        wrapped = f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="wps">{picture("choice")}</mc:Choice><mc:Fallback>{vml_picture("fallback")}</mc:Fallback></mc:AlternateContent>'
        body = (anchored("Body:", picture("body") + modern_text_box(boxed)) + anchored("Legacy:", vml_picture("legacy"))
                + anchored("Wrapped:", wrapped) + '<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'
                + '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>')
        media = {name: f"{name} bytes" for name in ("body", "boxed", "legacy", "choice", "fallback", "logo", "note")}
        extra = {f"word/media/{name}.png": data for name, data in media.items()}
        extra.update({
            "word/header1.xml": header, "word/footnotes.xml": footnotes,
            "word/_rels/header1.xml.rels": f'<Relationships xmlns="{PKG_R}">{image_rel("logo", "media/logo.png")}</Relationships>',
            "word/_rels/footnotes.xml.rels": f'<Relationships xmlns="{PKG_R}">{image_rel("noteImage", "media/note.png")}</Relationships>',
        })
        relationships = "".join(image_rel(rid, f"media/{rid}.png") for rid in ("body", "boxed", "legacy", "choice", "fallback"))
        relationships += (f'<Relationship Id="headerRef" Type="{R}/header" Target="header1.xml"/>'
                          f'<Relationship Id="footnotes" Type="{R}/footnotes" Target="footnotes.xml"/>')
        prose, meta, stderr = self.export_images(body, extra=extra, relationships=relationships)
        self.assertEqual(meta["images"], [
            image_entry(media["body"]), image_entry(media["boxed"]), image_entry(media["legacy"]),
            image_entry(media["choice"]), image_entry(media["note"], "word/footnotes.xml"),
            image_entry(media["logo"], "header"),
        ])
        self.assertIn(f"[Text box]\n\nBoxed caption.\n\n[Image {short_hash(media['boxed'])}]\n\n[/Text box]", prose)
        self.assertIn(f"Legacy:[Image {short_hash(media['legacy'])}]", prose)
        self.assertIn(f"Wrapped:[Image {short_hash(media['choice'])}]", prose)
        # Only the unread Fallback copy is still an unrendered part.
        unrendered = [wn for wn in meta["warnings"] if "Unrendered package part" in wn]
        self.assertEqual(unrendered, ["Unrendered package part: word/media/fallback.png; changes to its content are not compared."])
        self.assertNotIn(MISSING_IMAGE_NOTE, stderr)

    def test_block_level_compatibility_copies_record_images_once(self) -> None:
        def write(fallback: str) -> None:
            choice = anchored("Choice:", picture("choice"))
            backup = anchored("Fallback:", vml_picture("fallback"))
            body = paragraph("Before.") + f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="wps">{choice}</mc:Choice><mc:Fallback>{backup}</mc:Fallback></mc:AlternateContent>'
            make_docx(self.root / "essay.docx", body,
                      extra={"word/media/choice.png": "choice bytes", "word/media/fallback.png": fallback},
                      relationships=image_rel("choice", "media/choice.png") + image_rel("fallback", "media/fallback.png"))

        write("fallback bytes")
        self.cli("export", "essay.docx")
        prose, meta = self.exported()
        # Prose still reads both copies, as before; only the mc:Choice image is recorded. The
        # fallback's VML picture shows its line too (#134), as a DrawingML one would (#132).
        self.assertEqual(prose.decode("utf-8"), f"Before.\n\nChoice:[Image {short_hash('choice bytes')}]\n\n"
                                                f"Fallback:[Image {short_hash('fallback bytes')}]\n")
        self.assertEqual(json.loads(meta)["images"], [image_entry("choice bytes")])
        # So a changed fallback picture changes prose, though not the recorded images.
        write("changed fallback bytes")
        self.cli("check", "essay.docx", code=1)

    def test_external_and_dangling_images_are_recorded_without_reading_bytes(self) -> None:
        body = (anchored("Linked:", picture("linked", "link")) + anchored("No relationship:", picture("nowhere"))
                + anchored("No part:", picture("lost")))
        relationships = (image_rel("linked", "https://example.invalid/figure.png", external=True)
                         + image_rel("lost", "media/lost.png"))
        prose, meta, stderr = self.export_images(body, relationships=relationships)
        self.assertEqual(meta["images"], [
            {"part": "word/document.xml", "target": "https://example.invalid/figure.png"},
            {"part": "word/document.xml", "sha256": None},
            {"part": "word/document.xml", "sha256": None},
        ])
        self.assertIn(MISSING_IMAGE_NOTE, meta["warnings"])
        self.assertIn(MISSING_IMAGE_NOTE, stderr)
        self.assertEqual(prose, "Linked:[Image linked]\n\nNo relationship:[Image missing]\n\nNo part:[Image missing]\n")
        self.cli("check", "essay.docx")

    def test_corrupt_compressed_media_is_a_document_error(self) -> None:
        source = self.root / "essay.docx"
        make_docx(source, anchored("Figure:", picture("rId5")), extra={"word/media/image1.png": "picture " * 64},
                  relationships=image_rel("rId5", "media/image1.png"))
        with ZipFile(source) as archive:
            info = archive.getinfo("word/media/image1.png")
        data = bytearray(source.read_bytes())
        # Overwrite the start of the DEFLATE stream with an invalid block type.
        start = info.header_offset + 30 + len(info.filename.encode()) + len(info.extra)
        data[start:start + 8] = b"\xff" * 8
        source.write_bytes(bytes(data))
        result = self.cli("export", "essay.docx", code=2)
        self.assertIn("error: essay.docx:", result.stderr)
        self.assertNotIn("Traceback", result.stderr)
        self.assertFalse(self.companions()[0].exists())

    def test_unreferenced_media_still_warns_and_imageless_documents_record_an_empty_array(self) -> None:
        prose, meta, stderr = self.export_images(paragraph("Plain prose."), extra={"word/media/image9.png": "orphan"})
        self.assertEqual(meta["images"], [])
        self.assertIn("Unrendered package part: word/media/image9.png; changes to its content are not compared.", meta["warnings"])
        self.assertNotIn(IMAGE_NOTE, meta["warnings"])
        prose, meta, stderr = self.export_images(paragraph("Plain prose."))
        self.assertEqual(meta["images"], [])

    def review_report(self, old: str, new: str) -> str:
        """``pilcrow review old new``'s report, which must find a change; read as the UTF-8 it is
        written in, not the locale encoding ``cli`` decodes with (cp1252 on Windows)."""
        env = {**os.environ, "PYTHONPATH": os.pathsep.join((str(PROJECT / "src"), str(PROJECT)))}
        result = subprocess.run([sys.executable, "-m", "pilcrow", "review", old, new], cwd=self.root, env=env,
                                capture_output=True, timeout=20)
        self.assertEqual(result.returncode, 1, result)
        return result.stdout.decode("utf-8")

    def write_described(self, body: str, path: str = "essay.docx") -> None:
        make_docx(self.root / path, body, extra={"word/media/image1.png": "picture bytes"},
                  relationships=image_rel("rId5", "media/image1.png"))

    def test_alt_text_edits_make_check_stale_and_review_names_them(self) -> None:
        def figure(descr: str | None) -> str:
            # Word writes the same description on the drawing and on the picture.
            return anchored("Figure:", described_picture("rId5", descr, own=descr))

        self.write_described(figure("A red cat"))
        self.cli("export", "essay.docx")
        prose, meta = self.exported()
        data = json.loads(meta)
        self.assertEqual(data["images"], [{**image_entry("picture bytes"), "alt": "A red cat"}])
        self.assertIn(IMAGE_ALT_NOTE, data["warnings"])
        self.assertNotIn(IMAGE_NOTE, data["warnings"])
        self.assertEqual(prose.decode("utf-8"), f"Figure:[Image {short_hash('picture bytes')}: A red cat]\n")
        self.write_described(figure("A red cat"), "old.docx")
        for descr, line in (
            ("A blue dog", '~ image 1 (word/document.xml) alt text: "A red cat" → "A blue dog"'),
            (None, '~ image 1 (word/document.xml) alt text: "A red cat" → (none)'),
            ("", '~ image 1 (word/document.xml) alt text: "A red cat" → (none)'),
        ):
            with self.subTest(descr=descr):
                self.write_described(figure(descr))
                self.cli("check", "essay.docx", code=1)
                report = self.review_report("old.docx", "essay.docx")
                self.assertIn(f"Images:\n{line}\n", report)
                self.assertIn(f"-Figure:[Image {short_hash('picture bytes')}: A red cat]\n", report)
        # Adding alt text to an image that had none is a change too.
        self.write_described(figure(None))
        self.cli("export", "essay.docx")
        after = self.exported()
        self.assertEqual(after[0].decode("utf-8"), f"Figure:[Image {short_hash('picture bytes')}]\n")
        self.assertEqual(json.loads(after[1])["images"], [image_entry("picture bytes")])
        self.assertIn(IMAGE_NOTE, json.loads(after[1])["warnings"])
        self.write_described(figure(None), "old.docx")
        self.write_described(figure("A red cat"))
        self.cli("check", "essay.docx", code=1)
        report = self.review_report("old.docx", "essay.docx")
        self.assertIn('Images:\n~ image 1 (word/document.xml) alt text: (none) → "A red cat"\n', report)

    def test_alt_text_reads_the_same_from_either_attribute(self) -> None:
        def alt(body: str) -> list[dict[str, Any]]:
            self.write_described(body)
            self.cli("export", "essay.docx")
            images: list[dict[str, Any]] = json.loads(self.exported()[1])["images"]
            return images

        expected = [{**image_entry("picture bytes"), "alt": "A red cat"}]
        # On the drawing only, on the picture only, or spread over lines: one recorded value.
        self.assertEqual(alt(anchored("", described_picture("rId5", "A red cat"))), expected)
        self.assertEqual(alt(anchored("", described_picture("rId5", own="A red cat"))), expected)
        self.assertEqual(alt(anchored("", described_picture("rId5", " A red\n  cat ", own="A red cat"))), expected)
        self.cli("check", "essay.docx")
        self.write_described(anchored("", described_picture("rId5", own="A red cat")))
        self.cli("check", "essay.docx")
        # The drawing's description wins over the picture's own, as in Word's alt text pane.
        self.assertEqual(alt(anchored("", described_picture("rId5", "A red cat", own="A cat"))), expected)
        # A title is recorded apart from the description, and only when present.
        self.assertEqual(alt(anchored("", described_picture("rId5", title="Cat"))),
                         [{**image_entry("picture bytes"), "alt_title": "Cat"}])
        self.assertEqual(alt(anchored("", described_picture("rId5", "", own=" ", title=""))),
                         [image_entry("picture bytes")])
        # A legacy VML picture keeps its alt text on the shape.
        vml = vml_picture("rId5").replace('id="Picture 1"', 'id="Picture 1" alt="A red cat"')
        self.assertEqual(alt(anchored("", vml)), expected)

    def test_grouped_pictures_keep_their_own_alt_text(self) -> None:
        def member(rid: str, descr: str | None) -> str:
            props = "" if descr is None else f' descr="{descr}"'
            return (f'<pic:pic xmlns:pic="{PIC}"><pic:nvPicPr><pic:cNvPr id="2" name="p"{props}/></pic:nvPicPr>'
                    f'<pic:blipFill><a:blip r:embed="{rid}"/></pic:blipFill></pic:pic>')
        group = (f'<w:drawing><wp:anchor xmlns:wp="{WP}"><wp:docPr id="1" name="Group 1" descr="Two pets"/>'
                 f'<a:graphic xmlns:a="{A}"><a:graphicData uri="{WPG}"><wpg:wgp xmlns:wpg="{WPG}">'
                 f'{member("rId5", "A red cat")}{member("rId6", None)}</wpg:wgp></a:graphicData></a:graphic>'
                 '</wp:anchor></w:drawing>')
        make_docx(self.root / "essay.docx", anchored("Group:", group),
                  extra={"word/media/image1.png": "cat bytes", "word/media/image2.png": "dog bytes"},
                  relationships=image_rel("rId5", "media/image1.png") + image_rel("rId6", "media/image2.png"))
        self.cli("export", "essay.docx")
        self.assertEqual(json.loads(self.exported()[1])["images"],
                         [{**image_entry("cat bytes"), "alt": "A red cat"}, image_entry("dog bytes")])

    def test_documents_without_alt_text_or_wordart_keep_their_companions(self) -> None:
        # Companions exported by agent/improvements before alt text and WordArt were recorded
        # (87a23c6): DrawingML, described-but-empty and VML pictures, and a WordArt shape type
        # with no text, must export byte for byte the same.
        shape_type = vml_wordart("unused").split("<v:shape ")[0] + "</w:pict>"
        body = (paragraph("Caption above.") + anchored("Figure:", picture("rId5"))
                + anchored("Described:", described_picture("rId6")) + anchored("Legacy:", vml_picture("rId7"))
                + anchored("Shape type:", shape_type))
        make_docx(self.root / "essay.docx", body, extra={f"word/media/image{i}.png": f"picture {i}" for i in (5, 6, 7)},
                  relationships="".join(image_rel(f"rId{i}", f"media/image{i}.png") for i in (5, 6, 7)))
        self.cli("export", "essay.docx")
        prose, meta = self.exported()
        # Re-pinned when pictures got prose lines (#132): the two DrawingML pictures moved, from
        # [Unsupported drawing] to [Image <hash>], and their placeholder warning left the metadata;
        # and again when VML pictures did (#134), for the VML picture.
        self.assertEqual(hashlib.sha256(prose).hexdigest(),
                         "e8374e87799a1252e0429931f2a3c732cec7b78948fe59f041f5d4b02d5a6c74", prose)
        # Re-pinned when recognised drawings stopped warning about their wrapper markup (#77):
        # only the generic drawing, inline, graphic and picture warnings left the metadata; and
        # when VML pictures got prose lines (#134): only the VML picture's shape and imagedata
        # warnings left (the shape type's w:pict still warns).
        self.assertEqual(hashlib.sha256(meta).hexdigest(),
                         "3936e94d5264d63996d479bdf7ad97a3181c2802704d7f4f270d96369028e626", meta)
        self.assertNotIn("objects", json.loads(meta))

    def test_wordart_text_edits_make_check_stale_and_review_names_them(self) -> None:
        def write(text: str, path: str = "essay.docx") -> None:
            make_docx(self.root / path, anchored("Banner:", vml_wordart(text)))

        write("SALE")
        self.cli("export", "essay.docx")
        prose, meta = self.exported()
        self.assertEqual(prose, b"Banner:[Unsupported pict]\n", "WordArt is still not rendered in prose")
        data = json.loads(meta)
        self.assertEqual(data["objects"], [wordart_entry("SALE")])
        self.assertIn("Unsupported pict: content is not rendered in prose; inspect the DOCX in Word.", data["warnings"])
        self.assertEqual(data["images"], [])
        write("SALE", "old.docx")
        write("CLOSED")
        self.cli("check", "essay.docx", code=1)
        report = self.review_report("old.docx", "essay.docx")
        self.assertIn('Charts, diagrams and embedded objects:\n~ WordArt 1 (word/document.xml): "SALE" → "CLOSED"\n',
                      report)
        # Whitespace is normalised like other recorded text.
        write("  SALE\n ")
        self.cli("check", "essay.docx")

    def test_wordart_follows_tracked_deletions_and_compatibility_copies(self) -> None:
        def objects(body: str) -> list[dict[str, Any]] | None:
            _, meta = self.export_objects(body)
            return meta.get("objects")

        deleted = f'<w:p>{run("Kept.")}<w:del w:id="1" w:author="Ada"><w:r>{vml_wordart("Gone")}</w:r></w:del></w:p>'
        self.assertIsNone(objects(deleted))
        moved = f'<w:p>{run("Kept.")}<w:moveFrom w:id="1" w:author="Ada"><w:r>{vml_wordart("Gone")}</w:r></w:moveFrom></w:p>'
        self.assertIsNone(objects(moved))
        inserted = f'<w:p>{run("Kept.")}<w:ins w:id="1" w:author="Ada"><w:r>{vml_wordart("New")}</w:r></w:ins></w:p>'
        self.assertEqual(objects(inserted), [wordart_entry("New")])
        both = (f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="v">{vml_wordart("SALE")}</mc:Choice>'
                f'<mc:Fallback>{vml_wordart("SALE")}</mc:Fallback></mc:AlternateContent>')
        self.assertEqual(objects(f"<w:p><w:r>{both}</w:r></w:p>"), [wordart_entry("SALE")])
        block = both.replace(vml_wordart("SALE"), f'<w:p><w:r>{vml_wordart("SALE")}</w:r></w:p>')
        self.assertEqual(objects(block), [wordart_entry("SALE")])
        # In document order with other objects, and by story part.
        header = f'<w:hdr xmlns:w="{W}" xmlns:r="{R}"><w:p><w:r>{vml_wordart("Head")}</w:r></w:p></w:hdr>'
        body = (f'<w:p><w:r>{vml_wordart("One")}</w:r>{symbol()}<w:r>{vml_wordart("Two")}</w:r></w:p>'
                '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>')
        _, meta = self.export_objects(body, extra={"word/header1.xml": header},
                                      relationships=f'<Relationship Id="headerRef" Type="{R}/header" Target="header1.xml"/>')
        self.assertEqual(meta["objects"], [
            wordart_entry("One"), {"kind": "symbol", "part": "word/document.xml", "font": "Symbol", "char": "F061"},
            wordart_entry("Two"), wordart_entry("Head", "header")])

    def export_objects(self, body: str, **options: Any) -> tuple[str, dict[str, Any]]:
        make_docx(self.root / "essay.docx", body, **options)
        self.cli("export", "essay.docx")
        prose, meta = self.exported()
        return prose.decode("utf-8"), json.loads(meta)

    def test_equation_and_symbol_edits_make_check_stale(self) -> None:
        def body(power: str = "2", char: str = "F061", font: str = "Symbol") -> str:
            return f'<w:p>{run("Energy: ")}{equation(energy(power))}{run(" and ")}{symbol(char, font)}</w:p>'

        prose, meta = self.export_objects(body())
        self.assertEqual(prose, "Energy: [Math: E=mc^2] and α\n")
        # The fingerprints are what they were before equations had prose.
        self.assertEqual(meta["objects"], [
            equation_entry(energy_form()),
            {"kind": "symbol", "part": "word/document.xml", "font": "Symbol", "char": "F061"},
        ])
        self.assertIn(MATH_NOTE, meta["warnings"])
        self.assertFalse([w for w in meta["warnings"] if "oMath" in w or "XML construct" in w], meta["warnings"])
        self.assertIn(SYMBOL_NOTE, meta["warnings"])
        self.assertFalse([w for w in meta["warnings"] if "sym" in w and w != SYMBOL_NOTE], meta["warnings"])
        companions = self.exported()
        # Exporting the same document again gives byte-identical companions.
        self.cli("export", "essay.docx")
        self.assertEqual(self.exported(), companions)
        for changed in (body("3"), body(char="F062"), body(font="Wingdings")):
            make_docx(self.root / "essay.docx", changed)
            result = self.cli("check", "essay.docx", code=1)
            self.assertIn("STALE", result.stdout + result.stderr)
        # w:char is a hex number: its letter case is not a change.
        make_docx(self.root / "essay.docx", body(char="f061"))
        self.cli("check", "essay.docx")
        make_docx(self.root / "essay.docx", body("3"))
        self.cli("export", "essay.docx")
        self.cli("check", "essay.docx")
        after = self.exported()
        self.assertEqual(after[0], "Energy: [Math: E=mc^3] and α\n".encode())
        self.assertEqual(json.loads(after[1])["objects"][0], equation_entry(energy_form("3")))

    def test_documents_without_equations_or_symbols_have_no_objects_key(self) -> None:
        _, meta = self.export_objects(paragraph("Plain prose."))
        self.assertNotIn("objects", meta)
        # A tracked deletion is not in the accepted view: its equation and symbol are not recorded.
        deleted = f'<w:p>{run("Kept.")}<w:del w:id="1" w:author="Ada"><w:r>{equation()}</w:r>{symbol()}</w:del></w:p>'
        _, meta = self.export_objects(deleted)
        self.assertNotIn("objects", meta)
        inserted = f'<w:p>{run("Kept.")}<w:ins w:id="1" w:author="Ada">{equation()}{symbol()}</w:ins></w:p>'
        _, meta = self.export_objects(inserted)
        self.assertEqual([entry["kind"] for entry in meta["objects"]], ["equation", "symbol"])

    def test_equations_in_notes_headers_and_text_boxes_are_recorded_by_part(self) -> None:
        header = f'<w:hdr xmlns:w="{W}" xmlns:r="{R}"><w:p>{equation("h")}</w:p></w:hdr>'
        footnotes = (f'<w:footnotes xmlns:w="{W}" xmlns:r="{R}"><w:footnote w:id="1">'
                     f'<w:p>{equation("f")}</w:p></w:footnote></w:footnotes>')
        boxed = f'<w:p>{equation("t")}</w:p>'
        # An equation paragraph: one entry for the m:oMathPara, not one per m:oMath inside it.
        display = (f'<m:oMathPara xmlns:m="{M}"><m:oMath>{math_run("a")}</m:oMath>'
                   f'<m:oMath>{math_run("b")}</m:oMath></m:oMathPara>')
        body = (f'<w:p>{equation("b")}</w:p>' + anchored("Box:", modern_text_box(boxed)) + f"<w:p>{display}</w:p>"
                + '<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'
                + '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>')
        relationships = (f'<Relationship Id="headerRef" Type="{R}/header" Target="header1.xml"/>'
                         f'<Relationship Id="footnotes" Type="{R}/footnotes" Target="footnotes.xml"/>')
        _, meta = self.export_objects(body, extra={"word/header1.xml": header, "word/footnotes.xml": footnotes},
                                      relationships=relationships)
        para_form = [f"{{{M}}}oMathPara", [], "", [simple_form("a"), simple_form("b")]]
        self.assertEqual(meta["objects"], [
            equation_entry(simple_form("b")), equation_entry(simple_form("t")), equation_entry(para_form),
            equation_entry(simple_form("f"), "word/footnotes.xml"),
            equation_entry(simple_form("h"), "header"),
        ])

    def test_equation_fingerprint_is_the_accepted_view_without_formatting(self) -> None:
        def write(inner: str) -> None:
            make_docx(self.root / "essay.docx", f"<w:p>{equation(inner)}</w:p>")

        base = (f'<m:sSup><m:e>{math_run("E")}</m:e><m:sup>{math_run("2")}</m:sup></m:sSup>'
                f'<m:nary><m:naryPr><m:chr m:val="∑"/></m:naryPr><m:sub/><m:sup/><m:e>{math_run("x")}</m:e></m:nary>')
        write(base)
        self.cli("export", "essay.docx")
        fresh = [
            # Run and control character formatting, revision IDs, proofing marks, bookmarks, comment markers.
            base.replace("<m:r>", '<m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:i/></w:rPr>'),
            base.replace("<m:naryPr>", '<m:naryPr><m:ctrlPr><w:rPr><w:rFonts w:ascii="Cambria Math"/></w:rPr></m:ctrlPr>'),
            base.replace("<m:r>", '<m:r w:rsidR="00A1B2C3" w:rsidRPr="00D4E5F6">'),
            base.replace("<m:sSup>", '<w:proofErr w:type="spellStart"/><w:bookmarkStart w:id="0" w:name="_Ref1"/><m:sSup>')
            .replace("</m:nary>", '</m:nary><w:bookmarkEnd w:id="0"/><w:proofErr w:type="spellEnd"/>'),
            base.replace("<m:sSup>", '<w:commentRangeStart w:id="3"/><m:sSup>')
            .replace("</m:sSup>", '</m:sSup><w:commentRangeEnd w:id="3"/><w:commentReference w:id="3"/>'),
            # A tracked deletion is not in the accepted view.
            base + f'<w:del w:id="9" w:author="Ada" w:date="2026-01-01T00:00:00Z">{math_run("+1")}</w:del>',
            # A tracked insertion of the same content is the same accepted view.
            base.replace(math_run("x"), f'<w:ins w:id="7" w:author="Ada">{math_run("x")}</w:ins>'),
        ]
        for variant in fresh:
            with self.subTest(variant=variant):
                write(variant)
                self.cli("check", "essay.docx")
        stale = [
            base + f'<w:ins w:id="9" w:author="Ada">{math_run("+1")}</w:ins>',
            base.replace(math_run("2"), math_run("3")),
            base.replace(math_run("x"), math_run(" x")),  # m:t text is kept exactly
            base.replace('m:val="∑"', 'm:val="∏"'),  # structure properties carry meaning
            base.replace("<m:sSup>", "<m:sSub>").replace("</m:sSup>", "</m:sSub>").replace("m:sup>", "m:sub>", 2),
        ]
        for variant in stale:
            with self.subTest(variant=variant):
                write(variant)
                self.cli("check", "essay.docx", code=1)

    def test_block_level_equations_are_recorded(self) -> None:
        # OOXML allows math directly in the body, a table cell, a block-level insertion, and a
        # block-level compatibility copy; deleted block-level math is not in the accepted view.
        cell = f"<w:tbl><w:tr><w:tc>{equation('c', para=True)}</w:tc></w:tr></w:tbl>"
        inserted = f'<w:ins w:id="1" w:author="Ada">{equation("i", para=True)}</w:ins>'
        deleted = f'<w:del w:id="2" w:author="Ada">{equation("d", para=True)}</w:del>'
        compatible = (f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="m">{equation("m", para=True)}'
                      f'</mc:Choice><mc:Fallback>{equation("f", para=True)}</mc:Fallback></mc:AlternateContent>')
        body = paragraph("Before.") + equation("b", para=True) + cell + inserted + deleted + compatible

        def para_entry(text: str) -> dict[str, Any]:
            return equation_entry([f"{{{M}}}oMathPara", [], "", [simple_form(text)]])

        prose, meta = self.export_objects(body)
        self.assertEqual(meta["objects"], [para_entry(t) for t in "bcim"])
        # Block-level math is a paragraph of its own; only the chosen compatibility copy renders.
        self.assertEqual(prose, "Before.\n\n[Math: b]\n\n[Table]\n\n| [Math: c] |\n\n"
                                "[/Table]\n\n[Math: i]\n\n[Math: m]\n")
        make_docx(self.root / "essay.docx", body.replace(equation("b", para=True), equation("B", para=True)))
        self.cli("check", "essay.docx", code=1)

    def test_compatibility_copies_record_one_equation(self) -> None:
        inline = (f'<w:p>{run("Formula: ")}<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="m">'
                  f'{equation(para=True)}</mc:Choice><mc:Fallback><w:r>{vml_picture("fallback")}</w:r></mc:Fallback>'
                  "</mc:AlternateContent></w:p>")
        block = (f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="m"><w:p>{equation()}</w:p></mc:Choice>'
                 f'<mc:Fallback>{anchored("", vml_picture("fallback"))}</mc:Fallback></mc:AlternateContent>')
        media = {"word/media/fallback.png": "fallback bytes"}
        para_form = [f"{{{M}}}oMathPara", [], "", [simple_form()]]
        for body, form, expected_prose in (
            (inline, para_form, "Formula: [Math: E=mc2]\n"),
            (block, simple_form(), "[Math: E=mc2]\n"),
        ):
            with self.subTest(body=body):
                prose, meta = self.export_objects(body, extra=media, relationships=image_rel("fallback", "media/fallback.png"))
                self.assertEqual(prose, expected_prose)
                self.assertEqual(meta["objects"], [equation_entry(form)])
                self.assertEqual(meta["images"], [])

    def test_chart_diagram_embedded_object_and_chunk_edits_make_check_stale(self) -> None:
        def write(body: str = OBJECT_BODY, **parts: str) -> None:
            make_docx(self.root / "essay.docx", body, extra=object_parts(**parts), relationships=OBJECT_RELS)

        write()
        self.cli("export", "essay.docx")
        prose, meta = self.exported()
        data = json.loads(meta)
        parts = object_parts()
        self.assertEqual(data["objects"], [
            chart_entry(parts["word/charts/chart1.xml"]),
            part_entry("diagram", parts["word/diagrams/data1.xml"]),
            part_entry("embedded object", parts["word/embeddings/Microsoft_Excel_Worksheet.xlsx"], prog_id="Excel.Sheet.12"),
            part_entry("imported chunk", parts["word/afchunk.htm"]),
        ])
        # The diagram's text is shown after its paragraph; the other objects keep their placeholders.
        self.assertEqual(prose.decode("utf-8"), "Results: [Unsupported drawing][Unsupported object]"
                                                "\n\n[Diagram]\n\n- Plan\n\n[/Diagram]\n\n[Unsupported altChunk]\n")
        # Hashed parts are compared now; formatting parts and the chart's workbook still are not.
        unrendered = sorted(wn.split(";")[0].removeprefix("Unrendered package part: ")
                            for wn in data["warnings"] if wn.startswith("Unrendered package part"))
        self.assertEqual(unrendered, ["word/diagrams/colors1.xml", "word/diagrams/layout1.xml",
                                      "word/diagrams/quickStyle1.xml", "word/embeddings/chart_workbook.xlsx"])
        self.assertIn("Unsupported object: content is not rendered in prose; inspect the DOCX in Word.", data["warnings"])
        # Exporting the same document again gives byte-identical companions.
        self.cli("export", "essay.docx")
        self.assertEqual(self.exported(), (prose, meta))
        edits: list[dict[str, Any]] = [{"value": "99"}, {"workbook": "workbook v2"}, {"node": "Build"},
                                       {"chunk": "Other text"}]
        for edit in edits:
            with self.subTest(edit=edit):
                write(**edit)
                result = self.cli("check", "essay.docx", code=1)
                self.assertIn("STALE", result.stdout + result.stderr)
        # Neither workbook a chart reads its values from nor diagram formatting is fingerprinted.
        changed = object_parts()
        changed["word/embeddings/chart_workbook.xlsx"] = "edited chart workbook"
        changed["word/diagrams/colors1.xml"] = "<colors edited='1'/>"
        make_docx(self.root / "essay.docx", OBJECT_BODY, extra=changed, relationships=OBJECT_RELS)
        self.cli("check", "essay.docx")
        # Adding or removing an object is a change too.
        added = OBJECT_BODY.replace("</w:p>", f'<w:r>{chart("chart")}</w:r></w:p>', 1)
        removed = OBJECT_BODY.replace(alt_chunk("chunk"), "")
        for body in (added, removed):
            with self.subTest(body=body):
                write(body)
                self.cli("check", "essay.docx", code=1)
        write(value="99")
        self.cli("export", "essay.docx")
        self.cli("check", "essay.docx")
        after = self.exported()
        self.assertEqual(after[0], prose, "chart edits must not alter the prose")
        self.assertNotEqual(after[1], meta)

    def test_objects_in_headers_notes_and_text_boxes_are_recorded_by_part(self) -> None:
        chart_rels = f'<Relationships xmlns="{PKG_R}">{rel("hc", "chart", "charts/chart2.xml")}</Relationships>'
        header = f'<w:hdr xmlns:w="{W}" xmlns:r="{R}"><w:p><w:r>{chart("hc")}</w:r></w:p></w:hdr>'
        footnotes = (f'<w:footnotes xmlns:w="{W}" xmlns:r="{R}"><w:footnote w:id="1">'
                     f'<w:p><w:r>{chart("fc")}</w:r></w:p></w:footnote></w:footnotes>')
        footnote_rels = f'<Relationships xmlns="{PKG_R}">{rel("fc", "chart", "charts/chart3.xml")}</Relationships>'
        boxed = f'<w:p><w:r>{chart("chart")}</w:r></w:p>'
        # A chart in a tracked deletion is not in the accepted view.
        deleted = f'<w:p>{run("Kept.")}<w:del w:id="1" w:author="Ada"><w:r>{chart("chart")}</w:r></w:del></w:p>'
        body = (anchored("Box:", modern_text_box(boxed)) + deleted
                + '<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'
                + '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>')
        relationships = (rel("chart", "chart", "charts/chart1.xml") + rel("headerRef", "header", "header1.xml")
                         + rel("footnotes", "footnotes", "footnotes.xml"))
        extra = {"word/header1.xml": header, "word/_rels/header1.xml.rels": chart_rels,
                 "word/footnotes.xml": footnotes, "word/_rels/footnotes.xml.rels": footnote_rels,
                 "word/charts/chart1.xml": "<bodyChart/>", "word/charts/chart2.xml": "<headerChart/>",
                 "word/charts/chart3.xml": "<footnoteChart/>"}
        _, meta = self.export_objects(body, extra=extra, relationships=relationships)
        self.assertEqual(meta["objects"], [
            chart_entry("<bodyChart/>"),
            chart_entry("<footnoteChart/>", "word/footnotes.xml"),
            chart_entry("<headerChart/>", "header"),
        ])
        self.assertFalse([wn for wn in meta["warnings"] if "Unrendered package part" in wn], meta["warnings"])

    def test_renamed_object_part_with_the_same_content_stays_fresh(self) -> None:
        body = f'<w:p><w:r>{chart("chart")}</w:r></w:p>'
        make_docx(self.root / "essay.docx", body, extra={"word/charts/chart1.xml": "<chart/>"},
                  relationships=rel("chart", "chart", "charts/chart1.xml"))
        self.cli("export", "essay.docx")
        make_docx(self.root / "essay.docx", body, extra={"word/charts/chart2.xml": "<chart/>"},
                  relationships=rel("chart", "chart", "charts/chart2.xml"))
        self.cli("check", "essay.docx")

    def test_a_save_that_renumbers_chart_axes_keeps_check_fresh(self) -> None:
        # LibreOffice gives every c:axId and c:crossAx a new random value on each save (#77).
        def write(ids: tuple[str, str], **options: Any) -> None:
            make_docx(self.root / "essay.docx", anchored("Figure:", chart("chart")),
                      extra=chart_parts(crossed_chart(ids, **options)), relationships=rel("chart", "chart", "charts/chart1.xml"))

        write(("77217256", "2760290"))
        self.cli("export", "essay.docx")
        write(("90904435", "24668023"))
        self.cli("check", "essay.docx")
        write(("90904435", "24668023"), value="99")
        self.assertIn("STALE", self.cli("check", "essay.docx", code=1).stdout)

    def test_editing_only_a_ruby_guide_makes_check_stale(self) -> None:
        make_docx(self.root / "essay.docx", f"<w:p>{ruby('漢字', 'かんじ')}</w:p>")
        self.cli("export", "essay.docx")
        self.assertEqual(self.exported()[0], "漢字(かんじ)\n".encode())
        make_docx(self.root / "essay.docx", f"<w:p>{ruby('漢字', 'かんし')}</w:p>")
        self.assertIn("STALE", self.cli("check", "essay.docx", code=1).stdout)

    def test_linked_and_missing_object_parts(self) -> None:
        missing_note = ("Some chart, diagram, embedded object or imported chunk relationships are missing "
                        "or point to missing parts; those objects are recorded without a hash.")
        linked = f'<w:p><w:r>{ole_object("link", "Excel.Sheet.12", "Link")}</w:r></w:p>'
        _, meta = self.export_objects(linked, relationships=rel("link", "oleObject", "file:///C:/data/budget.xlsx", external=True))
        self.assertEqual(meta["objects"], [{"kind": "embedded object", "part": "word/document.xml",
                                            "prog_id": "Excel.Sheet.12", "target": "file:///C:/data/budget.xlsx"}])
        self.assertNotIn(missing_note, meta["warnings"])
        # A relationship that is missing, one whose part is missing, and a chart with no r:id at all.
        dangling = (f'<w:p><w:r>{chart("nowhere")}</w:r><w:r>{chart("gone")}</w:r>'
                    f'<w:r>{graphic(C, f"<c:chart xmlns:c={chr(34)}{C}{chr(34)}/>")}</w:r></w:p>{alt_chunk("gone")}')
        _, meta = self.export_objects(dangling, relationships=rel("gone", "chart", "charts/chart9.xml"))
        self.assertEqual(meta["objects"], [part_entry("chart", None)] * 3 + [part_entry("imported chunk", None)])
        self.assertIn(missing_note, meta["warnings"])

    def test_compatibility_copies_record_one_chart(self) -> None:
        # Word stores a chart in mc:Choice with a picture of it in mc:Fallback; an object only the
        # unselected copy references is not hashed, and keeps its unrendered-part warning.
        fallback = f'<w:r>{vml_picture("fallback")}</w:r><w:r>{ole_object("ole")}</w:r>'
        inline = (f'<w:p>{run("Chart: ")}<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="c14">'
                  f'<w:r>{chart("chart")}</w:r></mc:Choice><mc:Fallback>{fallback}</mc:Fallback>'
                  "</mc:AlternateContent></w:p>")
        block = (f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="c14"><w:p><w:r>{chart("chart")}</w:r></w:p>'
                 f'</mc:Choice><mc:Fallback><w:p>{fallback}</w:p></mc:Fallback></mc:AlternateContent>')
        extra = {"word/charts/chart1.xml": "<chart/>", "word/media/fallback.png": "fallback bytes",
                 "word/embeddings/oleObject1.bin": "ole bytes"}
        relationships = (rel("chart", "chart", "charts/chart1.xml") + image_rel("fallback", "media/fallback.png")
                         + rel("ole", "oleObject", "embeddings/oleObject1.bin"))
        ole = "Unrendered package part: word/embeddings/oleObject1.bin; changes to its content are not compared."
        picture = "Unrendered package part: word/media/fallback.png; changes to its content are not compared."
        # A block-level copy's prose is still read, so its VML picture shows its line (#134) and
        # its part is read for it, though not recorded.
        for body, expected in ((inline, [ole, picture]), (block, [ole])):
            with self.subTest(body=body):
                _, meta = self.export_objects(body, extra=extra, relationships=relationships)
                self.assertEqual(meta["objects"], [chart_entry("<chart/>")])
                self.assertEqual(meta["images"], [])
                unrendered = [wn for wn in meta["warnings"] if "Unrendered package part" in wn]
                self.assertEqual(unrendered, expected)

    def test_an_imported_chunk_inside_a_paragraph_is_recorded(self) -> None:
        body = f'<w:p>{run("Before.")}{alt_chunk("chunk")}</w:p>'
        _, meta = self.export_objects(body, extra={"word/afchunk.htm": "<p>x</p>"},
                                      relationships=rel("chunk", "aFChunk", "afchunk.htm"))
        self.assertEqual(meta["objects"], [part_entry("imported chunk", "<p>x</p>")])

    def test_deeply_nested_text_boxes_fail_cleanly(self) -> None:
        content = paragraph("Innermost.")
        for _ in range(400):
            # The Fallback copy is left empty: duplicating each level would double the fixture.
            content = anchored("", modern_text_box(content, fallback=""))
        make_docx(self.root / "essay.docx", content)
        result = self.cli("export", "essay.docx", code=2)
        self.assertIn("error: essay.docx:", result.stderr)
        self.assertNotIn("Traceback", result.stderr)
        self.assertFalse(self.companions()[0].exists())

    def test_setup_and_export_leave_git_index_and_history_untouched(self) -> None:
        self.init_git()
        make_docx(self.root / "essay.docx", paragraph("Original text."))
        (self.root / ".gitattributes").write_text("*.png binary\n", encoding="utf-8")
        self.git("add", ".")
        self.git("commit", "-qm", "Fixture baseline")
        index_before = hashlib.sha256((self.root / ".git/index").read_bytes()).digest()
        head_before = self.git("rev-parse", "HEAD")
        self.cli("setup", "--root", self.root)
        self.cli("export", "--all", "--root", self.root)
        attributes = (self.root / ".gitattributes").read_text(encoding="utf-8")
        self.assertIn("*.png binary", attributes)
        self.assertIn(".pilcrow", attributes)
        self.assertEqual(self.git("check-attr", "merge", "--", "essay.docx"), "essay.docx: merge: unset\n")
        self.assertIn("text: set", self.git("check-attr", "text", "--", ".pilcrow/essay.docx.prose.md"))
        self.assertEqual(hashlib.sha256((self.root / ".git/index").read_bytes()).digest(), index_before)
        self.assertEqual(self.git("rev-parse", "HEAD"), head_before)
        setup_before = attributes
        self.cli("setup", "--root", self.root)
        self.assertEqual((self.root / ".gitattributes").read_text(encoding="utf-8"), setup_before)
        self.git("add", ".")
        self.git("commit", "-qm", "Fixture companions")
        index_before = hashlib.sha256((self.root / ".git/index").read_bytes()).digest()
        head_before = self.git("rev-parse", "HEAD")
        make_docx(self.root / "essay.docx", paragraph("Revised text."))
        self.cli("export", "--all", "--root", self.root)
        diff = self.git("diff", "--", ".pilcrow/essay.docx.prose.md")
        self.assertIn("-Original text.", diff)
        self.assertIn("+Revised text.", diff)
        self.assertEqual(hashlib.sha256((self.root / ".git/index").read_bytes()).digest(), index_before)
        self.assertEqual(self.git("rev-parse", "HEAD"), head_before)


    def test_identical_names_and_excluded_directories(self) -> None:
        for name in ("chapter-a/report.docx", "chapter-b/report.docx"):
            make_docx(self.root / name, paragraph(name))
        for folder in (".git", ".venv", "venv", "env", "node_modules", "__pycache__", ".tox", ".nox", "build", "dist", ".pilcrow"):
            if folder == ".git":
                continue  # a fake .git is intentionally an error, not a standalone directory
            make_docx(self.root / folder / "skip.docx", paragraph("Excluded."))
        self.cli("export", "--all")
        self.assertIn(b"chapter-a/report.docx", self.exported("chapter-a/report.docx")[0])
        self.assertIn(b"chapter-b/report.docx", self.exported("chapter-b/report.docx")[0])
        companions = list((self.root / ".pilcrow").rglob("*.prose.md"))
        self.assertEqual(len(companions), 2)

    def test_discovery_from_git_subdirectory_does_not_ascend(self) -> None:
        self.init_git()
        make_docx(self.root / "outside.docx", paragraph("Outside."))
        nested = self.root / "nested"
        make_docx(nested / "inside.docx", paragraph("Inside."))
        self.cli("export", "--all", cwd=nested)
        self.assertTrue((nested / ".pilcrow/inside.docx.prose.md").exists())
        self.assertFalse((self.root / ".pilcrow").exists())

    def test_noop_export_keeps_mtimes_and_formatting_changes_are_ignored(self) -> None:
        make_docx(self.root / "essay.docx", paragraph("Same words."))
        self.cli("export", "essay.docx")
        for path in self.companions():
            os.utime(path, (1_600_000_000, 1_600_000_000))
        mtimes = [p.stat().st_mtime_ns for p in self.companions()]
        make_docx(self.root / "essay.docx", '<w:p><w:r><w:rPr><w:b/><w:i/></w:rPr><w:t>Same words.</w:t></w:r></w:p>')
        self.cli("check", "essay.docx")
        self.cli("export", "essay.docx")
        self.assertEqual([p.stat().st_mtime_ns for p in self.companions()], mtimes)

    def test_zip_compression_does_not_affect_freshness(self) -> None:
        source = self.root / "essay.docx"
        make_docx(source, paragraph("Same text."))
        self.cli("export", "essay.docx")
        with ZipFile(source) as archive:
            parts = [(name, archive.read(name)) for name in archive.namelist()]
        with ZipFile(source, "w") as archive:
            for name, content in reversed(parts):
                archive.writestr(name, content)  # ZIP_STORED rather than ZIP_DEFLATED
        self.cli("check", "essay.docx")

    def test_comment_changes_are_metadata_only(self) -> None:
        source = self.root / "essay.docx"
        relationships = f'<Relationship Id="comments" Type="{R}/comments" Target="comments.xml"/>'
        def write_comment(text: str) -> None:
            comments = f'<w:comments xmlns:w="{W}"><w:comment w:id="1" w:author="Ada">{paragraph(text)}</w:comment></w:comments>'
            make_docx(source, paragraph("Stable body."), extra={"word/comments.xml": comments}, relationships=relationships)
        write_comment("Please clarify.")
        self.cli("export", "essay.docx")
        before = self.exported()
        write_comment("Clarified, thank you.")
        self.cli("check", "essay.docx", code=1)
        self.cli("export", "essay.docx")
        after = self.exported()
        self.assertEqual(before[0], after[0])
        self.assertIn(b"Clarified, thank you.", after[1])
        self.assertNotEqual(before[1], after[1])

    def write_commented(self, body: str, comments: dict[str, str] | None = None, *,
                        extra: dict[str, str] | None = None, relationships: str = "") -> None:
        make_docx(self.root / "essay.docx", body,
                  extra={"word/comments.xml": comments_part(comments or {"1": "Note."}), **(extra or {})},
                  relationships=COMMENTS_REL + relationships)

    def write_threaded(self, comments: dict[str, str], para_ids: dict[str, str],
                       *entries: tuple[str, str | None, str | None], extended: bool = True) -> None:
        """A body anchoring every comment, with a comments-extended part holding ``entries``."""
        body = "".join(f"<w:p>{start(c)}{run(f'Passage {n}.')}{end(c)}</w:p>" for n, c in enumerate(comments))
        make_docx(self.root / "essay.docx", body,
                  extra={"word/comments.xml": comments_part(comments, para_ids),
                         **({"word/commentsExtended.xml": comments_extended(*entries)} if extended else {})},
                  relationships=COMMENTS_REL + (COMMENTS_EXT_REL if extended else ""))

    def comment_threads(self) -> list[tuple[str, bool | None, int | None]]:
        """Each exported comment's (text, resolved, reply_to), in review order."""
        review = json.loads(self.exported()[1])["review"]
        return [(item["text"], item["resolved"], item["reply_to"]) for item in review if item["kind"] == "comment"]

    def comment_anchors(self) -> dict[str, tuple[str | None, str | None]]:
        """Each exported comment's text -> (anchor, anchor_part)."""
        review = json.loads(self.exported()[1])["review"]
        return {item["text"]: (item["anchor"], item["anchor_part"]) for item in review if item["kind"] == "comment"}

    def test_moving_or_resizing_a_comment_range_is_stale_in_metadata_only(self) -> None:
        def write(before: str, anchored: str, after: str) -> None:
            self.write_commented(f"<w:p>{run(before)}{start('1')}{run(anchored)}{end('1')}{run(after)}</w:p>")
        write("The ", "first sentence.", " The second sentence.")
        self.cli("export", "essay.docx")
        self.assertEqual(self.comment_anchors(), {"Note.": ("first sentence.", "word/document.xml")})
        prose = self.exported()[0]
        for text in [("The first sentence. The ", "second sentence.", ""),  # moved
                     ("The ", "first sentence. The second", " sentence."),  # widened
                     ("The first ", "sentence.", " The second sentence.")]:  # narrowed
            before = self.exported()[1]
            write(*text)
            self.cli("check", "essay.docx", code=1)
            self.cli("export", "essay.docx")
            self.cli("check", "essay.docx")
            self.assertEqual(self.exported()[0], prose)
            self.assertNotEqual(self.exported()[1], before)
            self.assertEqual(self.comment_anchors()["Note."][0], text[1].strip())

    def test_renumbered_comment_ids_and_run_splits_do_not_churn(self) -> None:
        self.write_commented(f"<w:p>{run('Keep ')}{start('1')}{run('this phrase')}{end('1')}{run(' here.')}</w:p>"
                             f"<w:p>{start('2')}{run('Second.')}{end('2')}</w:p>",
                             {"1": "First note.", "2": "Second note."})
        self.cli("export", "essay.docx")
        before = self.exported()
        # Word renumbers comments on save; split runs, proofing marks and bookmarks are save churn.
        split = (f"<w:p>{run('Keep ')}{start('41')}<w:proofErr w:type=\"spellStart\"/>{run('thi')}{run('s ph')}"
                 f'<w:bookmarkStart w:id="0" w:name="mark"/>{run("rase")}<w:bookmarkEnd w:id="0"/>'
                 f"<w:proofErr w:type=\"spellEnd\"/>{end('41')}{run(' here.')}</w:p>"
                 f"<w:p>{start('007')}<w:r><w:t>Sec</w:t><w:t>ond.</w:t></w:r>{end('7')}</w:p>")
        self.write_commented(split, {"41": "First note.", "7": "Second note."})
        self.cli("check", "essay.docx")
        self.cli("export", "essay.docx")
        self.assertEqual(self.exported(), before)
        meta = json.loads(before[1])
        self.assertNotIn('"41"', before[1].decode())
        self.assertIn(COMMENT_NOTE, meta["warnings"])
        self.assertNotIn(UNANCHORED_COMMENT_NOTE, meta["warnings"])

    def test_comment_anchors_use_the_accepted_view(self) -> None:
        body = (f"<w:p>{start('1')}{run('Kept')}"
                '<w:ins w:id="10" w:author="Ben"><w:r><w:t xml:space="preserve"> added</w:t></w:r></w:ins>'
                '<w:del w:id="11" w:author="Ben"><w:r><w:delText xml:space="preserve"> removed</w:delText></w:r></w:del>'
                '<w:r><w:tab/><w:t>after</w:t><w:br/><w:t>a break</w:t></w:r>'
                f"{end('1')}</w:p>"
                # A range that ends inside deleted text still closes.
                f"<w:p>{start('2')}{run('Before deletion')}"
                f'<w:del w:id="12" w:author="Ben"><w:r><w:delText>gone</w:delText></w:r><w:commentRangeEnd w:id="2"/></w:del>'
                f"{reference('2')}{run(' outside.')}</w:p>")
        self.write_commented(body, {"1": "Accepted.", "2": "Ends in a deletion."})
        self.cli("export", "essay.docx")
        self.assertEqual(self.comment_anchors(), {"Accepted.": ("Kept added after a break", "word/document.xml"),
                                                  "Ends in a deletion.": ("Before deletion", "word/document.xml")})
        self.assertNotIn(UNCLOSED_COMMENT_NOTE, json.loads(self.exported()[1])["warnings"])

    def test_overlapping_nested_multi_paragraph_cell_and_note_ranges(self) -> None:
        footnotes = (f'<w:footnotes xmlns:w="{W}"><w:footnote w:id="1"><w:p>{run("Note ")}{start("6")}'
                     f'{run("anchored text")}{end("6")}</w:p></w:footnote></w:footnotes>')
        body = (f"<w:p>{start('1')}{run('Alpha ')}{start('2')}{run('beta ')}{end('1')}{run('gamma')}{end('2')}</w:p>"
                f"<w:p>{start('3')}{run('Outer ')}{start('4')}{run('inner')}{end('4')}{run(' outer.')}{end('3')}</w:p>"
                f"<w:p>{run('One ')}{start('5')}{run('paragraph')}</w:p>{paragraph('Next paragraph')}"
                f"<w:p>{run('ends')}{end('5')}</w:p>"
                f"<w:tbl><w:tr><w:tc><w:p>{run('Cell ')}{start('7')}{run('one')}</w:p></w:tc>"
                f"<w:tc><w:p>{run('cell two')}{end('7')}</w:p></w:tc></w:tr></w:tbl>"
                # Block-level markers between paragraphs, as Word writes for whole-paragraph ranges.
                f"{start('8')}{paragraph('Whole paragraph.')}<w:commentRangeEnd w:id=\"8\"/>"
                f"<w:p><w:r><w:footnoteReference w:id=\"1\"/></w:r>{reference('8')}</w:p>")
        comments = {str(n): f"Comment {n}." for n in range(1, 9)}
        self.write_commented(body, comments, extra={"word/footnotes.xml": footnotes},
                             relationships=f'<Relationship Id="footnotes" Type="{R}/footnotes" Target="footnotes.xml"/>')
        self.cli("export", "essay.docx")
        body_part = "word/document.xml"
        self.assertEqual(self.comment_anchors(), {
            "Comment 1.": ("Alpha beta", body_part),
            "Comment 2.": ("beta gamma", body_part),
            "Comment 3.": ("Outer inner outer.", body_part),
            "Comment 4.": ("inner", body_part),
            "Comment 5.": ("paragraph Next paragraph ends", body_part),
            "Comment 6.": ("anchored text", "word/footnotes.xml"),
            "Comment 7.": ("one cell two", body_part),
            "Comment 8.": ("Whole paragraph.", body_part),
        })
        # Moving a comment from the body to a note with the same anchored text changes anchor_part.
        footnotes = (f'<w:footnotes xmlns:w="{W}"><w:footnote w:id="1"><w:p>{run("Note ")}{start("1")}'
                     f'{run("Alpha beta")}{end("1")}</w:p></w:footnote></w:footnotes>')
        body = (f"<w:p>{run('Alpha ')}{run('beta')}</w:p>"
                f"<w:p><w:r><w:footnoteReference w:id=\"1\"/></w:r></w:p>")
        self.write_commented(body, {"1": "Comment 1."}, extra={"word/footnotes.xml": footnotes},
                             relationships=f'<Relationship Id="footnotes" Type="{R}/footnotes" Target="footnotes.xml"/>')
        self.cli("export", "essay.docx")
        self.assertEqual(self.comment_anchors(), {"Comment 1.": ("Alpha beta", "word/footnotes.xml")})

    def test_point_unreferenced_and_unclosed_comments(self) -> None:
        body = (f"<w:p>{run('Point here')}{reference('1')}{run(' and ')}{start('2')}{end('2')}{run('empty.')}</w:p>"
                f"<w:p>{run('Unclosed ')}{start('4')}{run('to the end')}</w:p>{paragraph('of the body.')}")
        self.write_commented(body, {"1": "Point.", "2": "Empty.", "3": "Nowhere.", "4": "Unclosed."})
        result = self.cli("export", "essay.docx")
        self.assertEqual(self.comment_anchors(), {
            "Point.": ("", "word/document.xml"),
            "Empty.": ("", "word/document.xml"),
            "Nowhere.": (None, None),
            "Unclosed.": ("to the end of the body.", "word/document.xml"),
        })
        warnings = json.loads(self.exported()[1])["warnings"]
        self.assertIn(UNANCHORED_COMMENT_NOTE, warnings)
        self.assertIn(UNCLOSED_COMMENT_NOTE, warnings)
        self.assertIn("null", result.stderr)
        # An end without a start runs from the start of its part.
        self.write_commented(f"{paragraph('From the start')}<w:p>{run('to here')}{end('1')}{run(' only.')}</w:p>")
        self.cli("export", "essay.docx")
        self.assertEqual(self.comment_anchors(), {"Note.": ("From the start to here", "word/document.xml")})
        self.assertIn(UNCLOSED_COMMENT_NOTE, json.loads(self.exported()[1])["warnings"])
        self.assertNotIn(UNANCHORED_COMMENT_NOTE, json.loads(self.exported()[1])["warnings"])

    def test_text_box_text_is_a_separate_story_for_comment_anchors(self) -> None:
        def write(box: str) -> None:
            # Comment 1 spans two body paragraphs; the first anchors a box holding comment 2.
            self.write_commented(f"<w:p>{start('1')}{run('Body first.')}<w:r>{modern_text_box(box)}</w:r></w:p>"
                                 f"<w:p>{run('Body last.')}{end('1')}</w:p>",
                                 {"1": "Body.", "2": "Box."})
        write(f"<w:p>{run('Box ')}{start('2')}{run('story.')}{end('2')}</w:p>")
        self.cli("export", "essay.docx")
        self.assertIn(b"[Text box]\n\nBox story.\n\n[/Text box]", self.exported()[0])
        self.assertEqual(self.comment_anchors(), {"Body.": ("Body first. Body last.", "word/document.xml"),
                                                  "Box.": ("story.", "word/document.xml")})
        self.assertNotIn(UNCLOSED_COMMENT_NOTE, json.loads(self.exported()[1])["warnings"])
        before = self.exported()[1]
        # Editing box text outside every range leaves both anchors, and the metadata, unchanged.
        write(f"<w:p>{run('Edited box ')}{start('2')}{run('story.')}{end('2')}</w:p>")
        self.cli("export", "essay.docx")
        self.assertEqual(self.exported()[1], before)
        # A range left open in a box runs to the end of the box, not into the body.
        write(f"<w:p>{start('2')}{run('Open in the box')}</w:p>")
        self.cli("export", "essay.docx")
        self.assertEqual(self.comment_anchors(), {"Body.": ("Body first. Body last.", "word/document.xml"),
                                                  "Box.": ("Open in the box", "word/document.xml")})
        self.assertIn(UNCLOSED_COMMENT_NOTE, json.loads(self.exported()[1])["warnings"])

    def test_resolving_a_comment_is_stale_in_metadata_only(self) -> None:
        comments, ids = {"1": "First.", "2": "Second."}, {"1": "1A2B3C4D", "2": "0F0F0F0F"}
        self.write_threaded(comments, ids, ("1A2B3C4D", None, "0"), ("0F0F0F0F", None, "0"))
        self.cli("export", "essay.docx")
        before = self.exported()
        self.assertEqual(self.comment_threads(), [("First.", False, None), ("Second.", False, None)])
        meta = json.loads(before[1])
        self.assertIn(COMMENT_NOTE, meta["warnings"])
        self.assertFalse([wn for wn in meta["warnings"] if "Unrendered package part" in wn], meta["warnings"])
        self.assertNotIn("1A2B3C4D", before[1].decode())
        # Resolving one comment in Word only flips w15:done.
        self.write_threaded(comments, ids, ("1A2B3C4D", None, "1"), ("0F0F0F0F", None, "0"))
        self.cli("check", "essay.docx", code=1)
        self.cli("export", "essay.docx")
        self.cli("check", "essay.docx")
        self.assertEqual(self.exported()[0], before[0])
        self.assertEqual(self.comment_threads(), [("First.", True, None), ("Second.", False, None)])
        # Other ST_OnOff spellings read the same; reopening is stale again.
        self.write_threaded(comments, ids, ("1A2B3C4D", None, "true"), ("0F0F0F0F", None, "off"))
        self.cli("check", "essay.docx")
        self.write_threaded(comments, ids, ("1A2B3C4D", None, "0"), ("0F0F0F0F", None, "0"))
        self.cli("check", "essay.docx", code=1)
        self.cli("export", "essay.docx")
        self.assertEqual(self.exported(), before)

    def test_replies_record_their_parent_position(self) -> None:
        comments, ids = {"1": "First.", "2": "Second."}, {"1": "11111111", "2": "22222222"}
        self.write_threaded(comments, ids, ("11111111", None, "0"), ("22222222", None, "0"))
        self.cli("export", "essay.docx")
        # Word writes a reply as a new comment whose commentEx names its parent's paraId.
        comments, ids = {**comments, "3": "Reply."}, {**ids, "3": "33333333"}
        self.write_threaded(comments, ids, ("11111111", None, "0"), ("22222222", None, "0"),
                            ("33333333", "11111111", "0"))
        self.cli("check", "essay.docx", code=1)
        self.cli("export", "essay.docx")
        self.assertEqual(self.comment_threads(),
                         [("First.", False, None), ("Second.", False, None), ("Reply.", False, 0)])
        # Re-parenting the reply is stale too.
        self.write_threaded(comments, ids, ("11111111", None, "0"), ("22222222", None, "0"),
                            ("33333333", "22222222", "0"))
        self.cli("check", "essay.docx", code=1)
        self.cli("export", "essay.docx")
        self.assertEqual(self.comment_threads()[2], ("Reply.", False, 1))
        self.cli("check", "essay.docx")

    def test_renumbered_comment_and_paragraph_ids_do_not_churn(self) -> None:
        self.write_threaded({"1": "First.", "2": "Reply."}, {"1": "11111111", "2": "22222222"},
                            ("11111111", None, "1"), ("22222222", "11111111", "0"))
        self.cli("export", "essay.docx")
        before = self.exported()
        self.assertEqual(self.comment_threads(), [("First.", True, None), ("Reply.", False, 0)])
        # Word renumbers w:id and regenerates paraIds consistently across parts on re-save.
        self.write_threaded({"40": "First.", "7": "Reply."}, {"40": "5e6f7a8b", "7": "0000ABCD"},
                            ("5E6F7A8B", None, "1"), ("0000abcd", "5e6f7a8b", "0"))
        self.cli("check", "essay.docx")
        self.cli("export", "essay.docx")
        self.assertEqual(self.exported(), before)
        for raw in ("11111111", "22222222", "5E6F7A8B", "0000ABCD", "durableId"):
            self.assertNotIn(raw, before[1].decode())

    def test_comment_threads_use_the_last_paragraph_and_tolerate_gaps(self) -> None:
        # Comments without a comments-extended part record unknown state, with no new warning.
        self.write_threaded({"1": "First.", "2": "Second."}, {"1": "11111111", "2": "22222222"}, extended=False)
        self.cli("export", "essay.docx")
        self.assertEqual(self.comment_threads(), [("First.", None, None), ("Second.", None, None)])
        plain = json.loads(self.exported()[1])["warnings"]
        # A commentEx refers to the last paragraph of a multi-paragraph comment, not the first.
        comments = (f'<w:comments xmlns:w="{W}" xmlns:w14="{W14}">'
                    f'<w:comment w:id="1" w:author="Ada"><w:p w14:paraId="0000000A">{run("Opening.")}</w:p>'
                    f'<w:p w14:paraId="0000000B">{run("Closing.")}</w:p></w:comment>'
                    f'<w:comment w:id="2" w:author="Ada"><w:p w14:paraId="0000000C">{run("Only.")}</w:p></w:comment>'
                    f'<w:comment w:id="3" w:author="Ada">{paragraph("No paraId.")}</w:comment>'
                    f'<w:comment w:id="4" w:author="Ada"><w:p w14:paraId="0000000D">{run("Self.")}</w:p></w:comment>'
                    f'<w:comment w:id="5" w:author="Ada"><w:p w14:paraId="0000000E">{run("No done.")}</w:p></w:comment>'
                    "</w:comments>")
        extended = comments_extended(
            ("0000000A", None, "1"),  # the first paragraph: no comment's last paragraph
            ("0000000B", None, "0"),
            ("0000000C", "FFFFFFFF", "1"),  # a dangling parent
            ("0000000C", "0000000B", "0"),  # a duplicate entry: the first one wins
            ("12345678", "0000000B", "1"),  # matches no comment
            ("0000000D", "0000000D", "0"),  # its own parent
            ("0000000E", "0000000B", None),
        )
        body = "".join(f"<w:p>{start(c)}{run(f'Passage {c}.')}{end(c)}</w:p>" for c in "12345")
        make_docx(self.root / "essay.docx", body,
                  extra={"word/comments.xml": comments, "word/commentsExtended.xml": extended},
                  relationships=COMMENTS_REL + COMMENTS_EXT_REL)
        self.cli("export", "essay.docx")
        self.assertEqual(self.comment_threads(), [
            ("Opening.Closing.", False, None), ("Only.", True, None), ("No paraId.", None, None),
            ("Self.", False, None), ("No done.", False, 0)])
        self.assertEqual(json.loads(self.exported()[1])["warnings"], plain)

    def test_comments_extended_part_coverage_and_errors(self) -> None:
        body = paragraph("No comments here.")
        extended = {"word/commentsExtended.xml": comments_extended()}
        # Not reached through the document's relationships, the part is still reported.
        make_docx(self.root / "essay.docx", body, extra=extended)
        self.cli("export", "essay.docx")
        self.assertIn("Unrendered package part: word/commentsExtended.xml; changes to its content are not compared.",
                      json.loads(self.exported()[1])["warnings"])
        make_docx(self.root / "essay.docx", body, extra=extended, relationships=COMMENTS_EXT_REL)
        self.cli("export", "essay.docx")
        self.assertFalse([wn for wn in json.loads(self.exported()[1])["warnings"] if "Unrendered" in wn])
        # A relationship to a missing or malformed part is an error, as for styles and numbering.
        make_docx(self.root / "essay.docx", body, relationships=COMMENTS_EXT_REL)
        result = self.cli("export", "essay.docx", code=2)
        self.assertIn("missing related part word/commentsExtended.xml", result.stderr)
        make_docx(self.root / "essay.docx", body, extra={"word/commentsExtended.xml": "<broken"},
                  relationships=COMMENTS_EXT_REL)
        result = self.cli("export", "essay.docx", code=2)
        self.assertIn("cannot parse word/commentsExtended.xml", result.stderr)

    def test_table_content_controls_and_cell_boundaries(self) -> None:
        body = '<w:tbl><w:sdt><w:sdtContent><w:tr><w:sdt><w:sdtContent><w:tc>'
        body += paragraph("One cell. Another sentence.")
        body += '</w:tc></w:sdtContent></w:sdt><w:tc>' + paragraph("Another cell.")
        body += '</w:tc></w:tr></w:sdtContent></w:sdt></w:tbl>'
        make_docx(self.root / "essay.docx", body)
        self.cli("export", "essay.docx")
        prose = self.exported()[0].decode()
        self.assertEqual(prose.count("[Cell]"), 2)
        self.assertIn("One cell.\nAnother sentence.", prose)
        self.assertIn("Another cell.", prose)

    def test_one_bad_input_does_not_silently_skip_other_documents(self) -> None:
        (self.root / "bad.docx").write_bytes(b"not a ZIP")
        make_docx(self.root / "good.docx", paragraph("Good text."))
        result = self.cli("export", "--all", code=2)
        self.assertIn("bad.docx", result.stderr)
        self.assertIn(b"Good text.", self.exported("good.docx")[0])

    def test_output_symlink_is_rejected(self) -> None:
        make_docx(self.root / "essay.docx", paragraph("Text."))
        target = self.root / "elsewhere"
        target.mkdir()
        try:
            (self.root / ".pilcrow").symlink_to(target, target_is_directory=True)
        except OSError:
            self.skipTest("symlink creation unavailable on this platform")
        self.cli("export", "essay.docx", code=2)
        self.assertEqual(list(target.iterdir()), [])

    def test_failed_atomic_replace_keeps_previous_companion(self) -> None:
        from pilcrow.cli import main
        source = self.root / "essay.docx"
        make_docx(source, paragraph("Before."))
        self.cli("export", source)
        before = self.exported()
        make_docx(source, paragraph("After."))
        stderr = io.StringIO()
        with (
            patch("pilcrow.files.os.replace", side_effect=OSError("simulated write failure")),
            redirect_stdout(io.StringIO()),
            redirect_stderr(stderr),
        ):
            status = main(["export", str(source), "--root", str(self.root)])
        self.assertEqual(status, 2)
        self.assertIn("simulated write failure", stderr.getvalue())
        self.assertEqual(self.exported(), before)
        self.assertEqual(list((self.root / ".pilcrow").glob(".pilcrow-tmp-*")), [])



    def test_setup_forces_conflict_for_both_sided_companion_edits(self) -> None:
        self.init_git()
        make_docx(self.root / "essay.docx", paragraph("First sentence.") + paragraph("Last sentence."))
        self.cli("export", "essay.docx")
        self.cli("setup")
        self.git("add", ".")
        self.git("commit", "-qm", "Baseline")
        original_branch = self.git("branch", "--show-current").strip()
        self.git("checkout", "-qb", "collaborator")
        make_docx(self.root / "essay.docx", paragraph("Collaborator sentence.") + paragraph("Last sentence."))
        self.cli("export", "essay.docx")
        self.git("add", ".")
        self.git("commit", "-qm", "Collaborator change")
        self.git("checkout", original_branch)
        make_docx(self.root / "essay.docx", paragraph("First sentence.") + paragraph("My sentence."))
        self.cli("export", "essay.docx")
        self.git("add", ".")
        self.git("commit", "-qm", "My change")
        result = subprocess.run(["git", "merge", "--no-edit", "collaborator"], cwd=self.root, capture_output=True, text=True)
        self.assertEqual(result.returncode, 1, result.stdout + result.stderr)
        conflicts = self.git("diff", "--name-only", "--diff-filter=U")
        self.assertIn(".pilcrow/essay.docx.prose.md", conflicts)
        self.assertIn("essay.docx", conflicts)
        # Regenerating from the chosen authoritative DOCX resolves companion content.
        self.cli("export", "essay.docx")
        self.cli("check", "essay.docx")

    def test_hidden_text_is_reported(self) -> None:
        make_docx(self.root / "essay.docx", '<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden words.</w:t></w:r></w:p>')
        result = self.cli("export", "essay.docx")
        self.assertIn("Hidden text is included", result.stderr)
        self.assertIn(b"Hidden words.", self.exported()[0])


class EquationTextTests(unittest.TestCase):
    """Equations as linear [Math: …] text in prose, read in process."""

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-math-")
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "essay.docx"

    def extract(self, body: str, **options: Any) -> tuple[str, dict[str, Any]]:
        from pilcrow.extract import extract

        make_docx(self.path, body, **options)
        result = extract(self.path)
        return result.prose, result.metadata

    def math(self, content: str) -> str:
        """The prose of one paragraph holding one equation with ``content``."""
        return self.extract(f"<w:p>{equation(content)}</w:p>")[0]

    def test_each_structure_has_its_linear_text(self) -> None:
        r = math_run
        cases = [
            # Text runs, whitespace collapsed; w:r inside math; formatting adds no text.
            (r(" a  +\n b "), "a + b"),
            (f'{r("x")}<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve"> if </w:t></w:r>{r("y")}', "x if y"),
            ('<m:r><m:rPr><m:sty m:val="p"/></m:rPr><w:rPr><w:rFonts w:ascii="Cambria Math"/></w:rPr><m:t>z</m:t></m:r>', "z"),
            # Fractions: an atom (one character, letters only, a number) is not wrapped.
            (structure("f", ("num", "a"), ("den", "b")), "a/b"),
            (structure("f", ("num", "a+b"), ("den", "2c")), "(a+b)/(2c)"),
            (structure("f", ("num", "dy"), ("den", "3.5")), "dy/3.5"),
            (structure("f", ("num", "n"), ("den", "k"), props='<m:type m:val="noBar"/>'), "n¦k"),
            (structure("f", ("num", "a"), ("den", "b"), props='<m:type m:val="skw"/>'), "a/b"),
            # Scripts.
            (structure("sSup", ("e", "x"), ("sup", "2")), "x^2"),
            (structure("sSup", ("e", "x"), ("sup", "n+1")), "x^(n+1)"),
            (structure("sSub", ("e", "x"), ("sub", "i")), "x_i"),
            (structure("sSubSup", ("e", "x"), ("sub", "i"), ("sup", "2")), "x_i^2"),
            (structure("sPre", ("sub", "i"), ("sup", "2"), ("e", "x")), "_i^2 x"),
            # Radicals: a degree shows unless it is hidden or empty.
            (structure("rad", ("deg", ""), ("e", "x"), props='<m:degHide m:val="1"/>'), "√(x)"),
            (structure("rad", ("deg", "3"), ("e", "x")), "√(3&x)"),
            (structure("rad", ("deg", "3"), ("e", "x+1"), props="<m:degHide/>"), "√(x+1)"),
            (structure("rad", ("deg", ""), ("e", "x"), props='<m:degHide m:val="off"/>'), "√(x)"),
            # Delimiters: defaults, custom characters, and an empty m:val for none.
            (structure("d", ("e", "a"), ("e", "b")), "(a|b)"),
            (structure("d", ("e", "0"), ("e", "1"), props='<m:begChr m:val="["/><m:sepChr m:val=","/>'), "[0,1)"),
            (structure("d", ("e", "x"), props='<m:begChr m:val="|"/><m:endChr m:val="|"/>'), "|x|"),
            (structure("d", ("e", "x"), props='<m:begChr m:val=""/><m:endChr m:val="}"/>'), "x}"),
            # N-ary operators.
            (structure("nary", ("sub", "i=1"), ("sup", "n"), ("e", structure("sSub", ("e", "x"), ("sub", "i"))),
                       props='<m:chr m:val="∑"/>'), "∑_(i=1)^n x_i"),
            (structure("nary", ("sub", "0"), ("sup", "1"), ("e", "f")), "∫_0^1 f"),
            (structure("nary", ("sub", ""), ("sup", ""), ("e", "x"),
                       props='<m:chr m:val="∏"/><m:subHide m:val="1"/><m:supHide/>'), "∏x"),
            (structure("nary", ("sub", "S"), ("sup", "T"), ("e", "x"), props="<m:supHide/>"), "∫_S x"),
            # Functions and limits.
            (structure("func", ("fName", "sin"), ("e", "x")), "sin x"),
            (structure("func", ("fName", structure("limLow", ("e", "lim"), ("lim", "n→∞"))),
                       ("e", structure("sSub", ("e", "a"), ("sub", "n")))), "lim_(n→∞) a_n"),
            (structure("limUpp", ("e", "max"), ("lim", "k")), "max^k"),
            # Accents, bars, group characters.
            (structure("acc", ("e", "x")), "x̂"),
            (structure("acc", ("e", "x+y"), props='<m:chr m:val="̃"/>'), "(x+y)̃"),
            (structure("bar", ("e", "x"), props='<m:pos m:val="top"/>'), "x̅"),
            (structure("bar", ("e", "x")), "x̲"),
            (structure("groupChr", ("e", "a+b")), "(a+b)⏟"),
            (structure("groupChr", ("e", "a"), props='<m:chr m:val="⏞"/><m:pos m:val="top"/>'), "a⏞"),
            # Boxes and phantoms show their content.
            (structure("box", ("e", "a+b")), "a+b"),
            (structure("borderBox", ("e", "E")), "E"),
            (structure("phant", ("e", "x"), props='<m:show m:val="0"/>'), "x"),
            # Matrices and equation arrays.
            ("<m:m><m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val=\"2\"/></m:mcPr></m:mc></m:mcs></m:mPr>"
             + "".join(f"<m:mr><m:e>{r(a)}</m:e><m:e>{r(b)}</m:e></m:mr>" for a, b in (("a", "b"), ("c", "d")))
             + "</m:m>", "[a, b; c, d]"),
            (structure("eqArr", ("e", "x=1"), ("e", "y=2")), "x=1; y=2"),
            # Nesting: a fraction inside a superscript inside a delimiter.
            (structure("d", ("e", structure("sSup", ("e", "x"), ("sup", structure("f", ("num", "a+b"), ("den", "2")))))),
             "(x^((a+b)/2))"),
            # A delimiter is not wrapped again as an operand.
            (structure("sSup", ("e", structure("d", ("e", "a+b"))), ("sup", "2")), "(a+b)^2"),
            (structure("sSup", ("e", structure("d", ("e", "a+b"), props='<m:begChr m:val=""/>')), ("sup", "2")),
             "(a+b))^2"),
        ]
        for content, expected in cases:
            with self.subTest(expected=expected):
                self.assertEqual(self.math(content), f"[Math: {expected}]\n")

    def test_an_equation_paragraph_shows_each_equation(self) -> None:
        display = (f'<m:oMathPara xmlns:m="{M}"><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr>'
                   f'<m:oMath>{math_run("a=1")}</m:oMath><m:oMath>{energy()}</m:oMath></m:oMathPara>')
        prose, meta = self.extract(f"<w:p>{run('So ')}{display}</w:p>")
        self.assertEqual(prose, "So [Math: a=1] [Math: E=mc^2]\n")
        self.assertEqual([entry["kind"] for entry in meta["objects"]], ["equation"])
        self.assertEqual(self.math(""), "[Math: (empty)]\n")
        self.assertEqual(self.extract(f'<w:p><m:oMathPara xmlns:m="{M}"/></w:p>')[0], "[Math: (empty)]\n")

    def test_block_level_math_is_its_own_paragraph(self) -> None:
        cell = f"<w:tbl><w:tr><w:tc>{paragraph('Cell.')}{equation('c', para=True)}</w:tc></w:tr></w:tbl>"
        body = paragraph("Before.") + equation(energy()) + cell + paragraph("After.")
        prose, _ = self.extract(body)
        self.assertEqual(prose, "Before.\n\n[Math: E=mc^2]\n\n[Table]\n\n[Row]\n\n[Cell]\n\nCell.\n\n[Math: c]\n\n"
                                "[/Row]\n\n[/Table]\n\nAfter.\n")

    def test_math_text_is_the_accepted_view(self) -> None:
        content = (math_run("a") + f'<w:ins w:id="1" w:author="Ada">{math_run("+b")}</w:ins>'
                   + f'<w:del w:id="2" w:author="Ada">{math_run("+c")}</w:del>'
                   + f'<w:moveFrom w:id="3" w:author="Ada">{math_run("+d")}</w:moveFrom>'
                   + f'<w:moveTo w:id="4" w:author="Ada">{math_run("+e")}</w:moveTo>')
        prose, meta = self.extract(f"<w:p>{equation(content)}</w:p>")
        self.assertEqual(prose, "[Math: a+b+e]\n")
        # Tracked changes inside an equation are not listed with the document's, as before.
        self.assertEqual(meta["review"], [])

    def test_an_unknown_math_element_shows_its_text_and_warns_once(self) -> None:
        unknown = f"<m:future>{math_run('q')}</m:future>"
        prose, meta = self.extract(f"<w:p>{equation(unknown + math_run('+') + unknown)}</w:p>")
        self.assertEqual(prose, "[Math: q+q]\n")
        self.assertEqual([w for w in meta["warnings"] if "future" in w],
                         ["Unsupported math construct future; rendered as its text, structure not shown."])
        self.assertFalse([w for w in meta["warnings"] if "XML construct" in w], meta["warnings"])
        # A symbol inside an equation keeps its placeholder unless it is a Symbol-font character.
        prose, meta = self.extract(f"<w:p>{equation(math_run('a') + symbol(font='Wingdings'))}</w:p>")
        self.assertEqual(prose, "[Math: a[Unsupported sym]]\n")
        self.assertIn(SYMBOL_WARNING, meta["warnings"])

    def test_sentences_never_split_inside_math(self) -> None:
        body = (f'<w:p>{run("We have ")}{equation("x. Y")}{run(" here. Next one.")}</w:p>'
                f'<w:p>{run("Count ")}{equation("n! Then")}{run(" ways? Yes.")}</w:p>'
                f'<w:p>{run("Ends with ")}{equation(math_run("y") + structure("f", ("num", "1"), ("den", "2")))}'
                f'{run(". Then more.")}</w:p>')
        prose, _ = self.extract(body)
        self.assertEqual(prose, "We have [Math: x. Y] here.\nNext one.\n\nCount [Math: n! Then] ways?\nYes.\n\n"
                                "Ends with [Math: y1/2].\nThen more.\n")
        # Headings, list items and hyperlink text show the same math text.
        heading = f'<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr>{run("Proof of ")}{equation("a. B")}</w:p>'
        item = f'<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>{run("Item ")}{equation("p! Q")}</w:p>'
        link = f'<w:p><w:hyperlink w:anchor="eq">{run("See ")}{equation("z")}</w:hyperlink></w:p>'
        prose, meta = self.extract(heading + item + link)
        self.assertEqual(prose, "## Proof of [Math: a. B]\n\n- Item [Math: p! Q]\n\nSee [Math: z]\n")
        self.assertEqual(meta["hyperlinks"], [{"text": "See [Math: z]", "target": "#eq", "part": "word/document.xml"}])

    def test_a_comment_anchor_over_math_holds_its_text(self) -> None:
        body = f'<w:p>{start("1")}{run("Energy: ")}{equation(energy())}{end("1")}</w:p>'
        _, meta = self.extract(body, extra={"word/comments.xml": comments_part({"1": "Check units."})},
                               relationships=COMMENTS_REL)
        (comment,) = meta["review"]
        self.assertEqual(comment["anchor"], "Energy: [Math: E=mc^2]")

    def test_deeply_nested_math_fails_cleanly(self) -> None:
        from pilcrow.extract import DocumentError

        # Rendering costs no more stack per level than the fingerprint: 200 nested fractions
        # exported before equations had prose, and still do.
        nested = "x"
        for _ in range(200):
            nested = structure("f", ("num", nested), ("den", "y"))
        prose, _ = self.extract(f"<w:p>{equation(nested)}</w:p>")
        self.assertTrue(prose.startswith("[Math: " + "(" * 199 + "x/y)/y)/y"), prose[:300])
        for _ in range(2800):
            nested = structure("f", ("num", nested), ("den", "y"))
        with self.assertRaises(DocumentError):
            self.extract(f"<w:p>{equation(nested)}</w:p>")
        # As a block of its own, too.
        with self.assertRaises(DocumentError):
            self.extract(equation(nested, para=True))

    def test_documents_without_math_keep_their_companions(self) -> None:
        # Pinned from the companions Pilcrow wrote before equations had prose.
        def outputs(sym: str) -> dict[str, str]:
            body = (paragraph("Title", '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>')
                    + paragraph("Dr. Smith wrote this. Art. 5 applies! Is it x. Y? Yes.")
                    + list_item("First item. Second sentence.", "1") + list_item("Nested.", "1", 1)
                    + "<w:tbl><w:tr><w:tc>" + paragraph("Cell text.") + "</w:tc><w:tc/></w:tr></w:tbl>"
                    + f'<w:p>{start("1")}{run("Commented passage.")}{end("1")}</w:p>'
                    + f'<w:p>{run("Kept ")}<w:ins w:id="5" w:author="Ada">{run("inserted")}</w:ins>'
                    + '<w:del w:id="6" w:author="Ada"><w:r><w:delText>gone</w:delText></w:r></w:del></w:p>'
                    + f'<w:p><w:hyperlink r:id="link">{run("A link")}</w:hyperlink>{sym}<w:r><w:br/></w:r>'
                    + f'{run("After break.")}</w:p>'
                    + anchored("Box:", modern_text_box(paragraph("Inside the box.")))
                    + anchored("Figure:", picture("img")) + f"<w:p>{checkbox('1')}</w:p>")
            relationships = (COMMENTS_REL + NUMBERING_REL + image_rel("img", "media/image1.png")
                             + rel("link", "hyperlink", "https://example.invalid/", external=True))
            extra = {"word/comments.xml": comments_part({"1": "Please check."}), "word/media/image1.png": "png bytes",
                     "word/numbering.xml": numbering(abstract_num("0", level(0), level(1, "decimal", "%2.")), num("1", "0"))}
            make_docx(self.path, body, extra=extra, relationships=relationships)
            return extract_outputs(self.path)

        self.assertEqual(outputs(symbol()), {
            # Re-pinned when legacy checkboxes got prose: the fixture's checkbox now reads ☒,
            # and the form field note says so; nothing else moved. Re-pinned again when the
            # picture's drawing markup stopped warning (#77); the prose did not move. Re-pinned
            # when Symbol-font characters got prose (#88): the symbol reads α and its note
            # replaced the two sym warnings; nothing else moved.
            # Re-pinned when single-line table rows became one line (#111); metadata did not move.
            # Re-pinned when numbered list items read "1." (#113): only the nested decimal item moved.
            # Re-pinned when pictures got prose lines (#132): only the figure's line moved, and
            # its placeholder warning left the metadata.
            # Re-pinned when form field names were left out (#184): only the checkbox's form
            # entry and the form field note moved.
            ".prose.md": "c1ee888fc144e8ac21aba837d28abf3155a6678239b383fbf117aed793e84599",
            ".meta.json": "cda9e1136028595e64d19f8b2fdb8019676f5c4edd4dbf8a86b66a20bf4463bf",
        })
        # Without a w:sym, the companions are those Pilcrow wrote before #88.
        self.assertEqual(outputs(""), {
            # Re-pinned when single-line table rows became one line (#111); metadata did not move.
            # Re-pinned when numbered list items read "1." (#113): only the nested decimal item moved.
            # Re-pinned when pictures got prose lines (#132), as above, and when form field
            # names were left out (#184), as above.
            ".prose.md": "4209dba25e3d0fd7569be917fb3adf48ecf7256c7fa639a37edbdb6073cc62cc",
            ".meta.json": "781479ae8c6145c83ddd167151bc2dfdd9717c89d674a3365834e6afc61044ff",
        })


class SymbolTextTests(unittest.TestCase):
    """Symbol-font w:sym characters as their Unicode letters, read in process (#88)."""

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-sym-")
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "essay.docx"

    def extract(self, body: str, **options: Any) -> tuple[str, dict[str, Any]]:
        from pilcrow.extract import extract

        make_docx(self.path, body, **options)
        result = extract(self.path)
        return result.prose, result.metadata

    def test_the_table_maps_codes_to_single_characters_outside_the_private_use_area(self) -> None:
        import unicodedata

        from pilcrow.extract import SYMBOL_FONT

        for code, char in SYMBOL_FONT.items():
            with self.subTest(code=hex(code)):
                self.assertTrue(0x20 <= code <= 0xFF)
                self.assertEqual(len(char), 1)
                self.assertNotEqual(unicodedata.category(char), "Co")
        spots = {0x41: "Α", 0x44: "Δ", 0x53: "Σ", 0x57: "Ω", 0x61: "α", 0x62: "β", 0x6C: "λ", 0x6D: "μ",
                 0x70: "π", 0x2D: "−", 0x22: "∀", 0xA3: "≤", 0xB3: "≥", 0xB1: "±", 0xB4: "×", 0xB9: "≠",
                 0xA5: "∞", 0xB7: "•", 0xD6: "√", 0xE5: "∑", 0xF2: "∫", 0xAC: "←", 0xAE: "→", 0xDE: "⇒",
                 0xDB: "⇔", 0xCE: "∈", 0xC6: "∅"}
        for code, char in spots.items():
            with self.subTest(code=hex(code)):
                self.assertEqual(SYMBOL_FONT[code], char)
        # Greek capitals are Greek letters, not their Latin look-alikes.
        for code in range(0x41, 0x5B):
            if code not in {0x4A, 0x56}:  # ϑ and ς
                with self.subTest(code=hex(code)):
                    self.assertIn("GREEK", unicodedata.name(SYMBOL_FONT[code]))
        # Codes whose only Unicode equivalent is in the Private Use Area are left out:
        # the radical, arrow and integral extenders and the bracket and brace pieces.
        for code in (0x60, 0xBD, 0xBE, *range(0xE6, 0xF1), 0xF4, *range(0xF6, 0x100)):
            with self.subTest(code=hex(code)):
                self.assertNotIn(code, SYMBOL_FONT)

    def test_a_symbol_font_character_reads_as_its_letter(self) -> None:
        for char, font in (("F061", "Symbol"), ("0061", "Symbol"), ("f061", "Symbol"), ("F061", "symbol"),
                           ("61", "SYMBOL")):
            with self.subTest(char=char, font=font):
                prose, meta = self.extract(f'<w:p>{run("Let ")}{symbol(char, font)}{run(" be the rate.")}</w:p>')
                self.assertEqual(prose, "Let α be the rate.\n")
                self.assertIn(SYMBOL_NOTE, meta["warnings"])
                self.assertNotIn(SYMBOL_WARNING, meta["warnings"])
                self.assertNotIn(SYM_CONSTRUCT_WARNING, meta["warnings"])
                # The fingerprint is unchanged: the font and code as Word wrote them.
                self.assertEqual(meta["objects"], [{"kind": "symbol", "part": "word/document.xml", "font": font,
                                                    "char": char.upper()}])
        prose, _ = self.extract(f'<w:p>{run("Let ")}{symbol()}{run(" be the rate, and ")}{symbol("F0A3")}'
                                f'{run(" 5. Then ")}{symbol("F0AE")}{run(" done.")}</w:p>')
        self.assertEqual(prose, "Let α be the rate, and ≤ 5.\nThen → done.\n")

    def test_other_fonts_and_unmapped_codes_keep_their_placeholder(self) -> None:
        cases = [("F0FC", "Wingdings"), ("F061", "Webdings"), ("F080", "Symbol"), ("F0F0", "Symbol"),
                 ("F0E6", "Symbol"), ("F060", "Symbol"), ("F100", "Symbol"), ("0100", "Symbol"),
                 ("F01F", "Symbol"), ("zz", "Symbol"), ("", "Symbol"), ("0xF061", "Symbol"),
                 ("F0610", "Symbol"), (" F061", "Symbol"), ("F061", "")]
        for char, font in cases:
            with self.subTest(char=char, font=font):
                prose, meta = self.extract(f'<w:p>{run("Mark ")}{symbol(char, font)}</w:p>')
                self.assertEqual(prose, "Mark [Unsupported sym]\n")
                self.assertIn(SYMBOL_WARNING, meta["warnings"])
                self.assertNotIn(SYMBOL_NOTE, meta["warnings"])
                self.assertNotIn(SYM_CONSTRUCT_WARNING, meta["warnings"])
        # Each kind gets its own note when a document holds both.
        prose, meta = self.extract(f'<w:p>{symbol("F0A3")}{symbol("F0FC", "Wingdings")}</w:p>')
        self.assertEqual(prose, "≤[Unsupported sym]\n")
        self.assertTrue({SYMBOL_NOTE, SYMBOL_WARNING} <= set(meta["warnings"]), meta["warnings"])

    def test_tracked_changes_comments_and_anchors_hold_the_character(self) -> None:
        body = (f'<w:p>{run("Old ")}<w:ins w:id="1" w:author="Ada">{run("New ")}{symbol()}</w:ins>'
                f'<w:del w:id="2" w:author="Ada"><w:r><w:delText>was </w:delText></w:r>{symbol("F062")}</w:del></w:p>'
                f'<w:p>{start("3")}{run("Rate ")}{symbol()}{run(" holds")}{end("3")}</w:p>')
        comments = (f'<w:comments xmlns:w="{W}"><w:comment w:id="3" w:author="Ada">'
                    f'<w:p>{run("Use ")}{symbol("F062")}{run(" here")}</w:p></w:comment></w:comments>')
        prose, meta = self.extract(body, extra={"word/comments.xml": comments}, relationships=COMMENTS_REL)
        self.assertEqual(prose, "Old New α\n\nRate α holds\n")
        changes = [{key: entry[key] for key in ("kind", "text")} for entry in meta["review"] if entry["kind"] != "comment"]
        self.assertEqual(changes, [{"kind": "ins", "text": "New α"}, {"kind": "del", "text": "was β"}])
        (comment,) = [entry for entry in meta["review"] if entry["kind"] == "comment"]
        self.assertEqual((comment["text"], comment["anchor"]), ("Use β here", "Rate α holds"))
        # An unmapped symbol is left out of that text, as before.
        prose, meta = self.extract(f'<w:p><w:ins w:id="1" w:author="Ada">{run("New ")}{symbol("F0FC", "Wingdings")}'
                                   "</w:ins></w:p>")
        self.assertEqual(prose, "New [Unsupported sym]\n")
        self.assertEqual(meta["review"][0]["text"], "New")

    def test_a_symbol_inside_an_equation_reads_as_its_letter(self) -> None:
        prose, meta = self.extract(f"<w:p>{equation(math_run('a+') + symbol() + math_run('=1'))}</w:p>")
        self.assertEqual(prose, "[Math: a+α=1]\n")
        self.assertIn(SYMBOL_NOTE, meta["warnings"])
        self.assertFalse([w for w in meta["warnings"] if "sym" in w and w != SYMBOL_NOTE], meta["warnings"])

    def test_a_symbol_in_a_field_code_is_hidden_and_adds_no_note(self) -> None:
        body = ('<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>'
                f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>{symbol()}<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>{run("Shown")}<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')
        prose, meta = self.extract(body)
        self.assertEqual(prose, "Shown\n")
        self.assertNotIn(SYMBOL_NOTE, meta["warnings"])


FONT_TABLE_REL = f'<Relationship Id="fonts" Type="{R}/fontTable" Target="fontTable.xml"/>'


def font_table(*fonts: tuple[str, str | None]) -> str:
    """A word/fontTable.xml listing each (name, w:charset value or None for no w:charset)."""
    entries = "".join(f'<w:font w:name="{escape(name)}">'
                      + ("" if charset is None else f'<w:charset w:val="{charset}"/>') + "</w:font>"
                      for name, charset in fonts)
    return f'<w:fonts xmlns:w="{W}">{entries}</w:fonts>'


def spelled(text: str, font: str = "Times New Roman", *, lower: bool = False) -> str:
    """``text`` written one w:sym per character, as text pasted from some legal databases arrives."""
    return "".join(symbol(f"{ord(c):04x}" if lower else f"{ord(c):04X}", font) for c in text)


class TextFontSymbolTests(unittest.TestCase):
    """A w:sym in an ordinary text font reads as its character, and an empty w:pict as nothing (#180)."""

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-textsym-")
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "essay.docx"

    def extract(self, body: str, **options: Any) -> tuple[str, dict[str, Any]]:
        from pilcrow.extract import extract

        make_docx(self.path, body, **options)
        result = extract(self.path)
        return result.prose, result.metadata

    def outputs(self, body: str, **options: Any) -> dict[str, bytes]:
        from pilcrow.extract import extract

        make_docx(self.path, body, **options)
        return extract(self.path).outputs()

    def assert_text_only(self, meta: dict[str, Any]) -> None:
        self.assertNotIn("objects", meta)
        self.assertFalse([w for w in meta["warnings"] if "sym" in w], meta["warnings"])

    def test_a_paragraph_spelled_in_symbols_reads_as_its_words(self) -> None:
        words = "Bu taraıfın şartı geçerli. Next one."
        mixed = (run("Kanun: ") + spelled(words[:12]) + spelled(words[12:], lower=True)
                 + run(" ends here."))
        prose, meta = self.extract(f"<w:p>{mixed}</w:p>")
        self.assertEqual(prose, f"Kanun: {words.split('. ')[0]}.\nNext one. ends here.\n")
        self.assert_text_only(meta)
        # A symbol joins the w:t text next to it into one word.
        prose, _ = self.extract(f"<w:p>{run('tara')}{spelled(chr(0x131))}{run('f')}</w:p>")
        self.assertEqual(prose, "taraıf\n")

    def test_the_same_paragraph_as_w_t_text_gives_the_same_companions(self) -> None:
        text = "The tıme has come. Aşık  veysel’s line."
        for lower in (False, True):
            with self.subTest(lower=lower):
                sym = self.outputs(f"<w:p>{spelled(text, lower=lower)}</w:p>"
                                   f"<w:p>{run('Plain ')}{spelled('x')}</w:p>")
                plain = self.outputs(f"<w:p>{''.join(run(c) for c in text)}</w:p>"
                                     f"<w:p>{run('Plain ')}{run('x')}</w:p>")
                self.assertEqual(sym, plain)

    def test_the_font_table_decides_which_fonts_are_symbol_fonts(self) -> None:
        cases = [
            # (font, font table entries, mapped)
            ("Times New Roman", None, True),
            ("Calibri", None, True),
            ("Wingdings", None, False),
            ("wingdings 2", None, False),
            ("Webdings", None, False),
            ("Marlett", None, False),
            ("MT Extra", None, False),
            ("Zapf Dingbats", None, False),
            ("ZapfDingbats", None, False),
            ("Pi Font", [("Pi Font", "02")], False),
            ("pi font", [("PI FONT", "02")], False),
            ("Times New Roman", [("Times New Roman", "A2")], True),
            ("Times New Roman", [("Times New Roman", "00")], True),
            ("Times New Roman", [("Times New Roman", "02")], False),
            ("Wingdings", [("Wingdings", "00")], True),
            ("Wingdings", [("Wingdings", None)], False),
            ("Custom", [("Custom", None)], True),
            ("Custom", [("Other", "02")], True),
            # The first entry of a name wins.
            ("Twice", [("Twice", "02"), ("Twice", "A2")], False),
        ]
        for font, table, mapped in cases:
            for related in (True, False):
                with self.subTest(font=font, table=table, related=related):
                    options: dict[str, Any] = {}
                    if table is not None:
                        options = {"extra": {"word/fontTable.xml": font_table(*table)},
                                   "relationships": FONT_TABLE_REL if related else ""}
                    prose, meta = self.extract(f"<w:p>{run('Mark ')}{symbol('0041', font)}</w:p>", **options)
                    if mapped:
                        self.assertEqual(prose, "Mark A\n")
                        self.assert_text_only(meta)
                    else:
                        self.assertEqual(prose, "Mark [Unsupported sym]\n")
                        self.assertIn(SYMBOL_WARNING, meta["warnings"])
                        self.assertEqual(meta["objects"], [{"kind": "symbol", "part": "word/document.xml",
                                                            "font": font, "char": "0041"}])

    def test_the_related_font_table_wins_over_the_part_name(self) -> None:
        extra = {"word/fonts2.xml": font_table(("Pi Font", "02")),
                 "word/fontTable.xml": font_table(("Pi Font", "00"))}
        relationship = f'<Relationship Id="fonts" Type="{R}/fontTable" Target="fonts2.xml"/>'
        prose, _ = self.extract(f"<w:p>{symbol('0041', 'Pi Font')}</w:p>", extra=extra, relationships=relationship)
        self.assertEqual(prose, "[Unsupported sym]\n")
        # An unreadable font table is no table: only the built-in list decides.
        broken = {"word/fontTable.xml": "<w:fonts"}
        prose, _ = self.extract(f"<w:p>{symbol('0041', 'Pi Font')}{symbol('0041', 'Wingdings')}</w:p>",
                                extra=broken, relationships=FONT_TABLE_REL)
        self.assertEqual(prose, "A[Unsupported sym]\n")

    def test_symbol_wingdings_and_webdings_are_unchanged(self) -> None:
        table = {"extra": {"word/fontTable.xml": font_table(("Symbol", "02"), ("Wingdings", "02"))},
                 "relationships": FONT_TABLE_REL}
        for options in ({}, table):
            with self.subTest(options=bool(options)):
                prose, meta = self.extract(f"<w:p>{symbol()}{symbol('0041')}{symbol('F0FC', 'Wingdings')}"
                                           f"{symbol('F061', 'Webdings')}{symbol('0100')}</w:p>", **options)
                self.assertEqual(prose, "αΑ[Unsupported sym][Unsupported sym][Unsupported sym]\n")
                self.assertEqual(len(meta["objects"]), 5)
                self.assertTrue({SYMBOL_NOTE, SYMBOL_WARNING} <= set(meta["warnings"]), meta["warnings"])

    def test_codes_that_name_no_text_keep_the_placeholder(self) -> None:
        for code in ("F000", "F0E0", "e000", "F8FF", "0009", "0000", "007F", "0085", "D800", "dfff",
                     "", "XYZ", "00041", "0x41", " 0041"):
            with self.subTest(code=code):
                prose, meta = self.extract(f"<w:p>{run('Mark ')}{symbol(code, 'Times New Roman')}</w:p>")
                self.assertEqual(prose, "Mark [Unsupported sym]\n")
                self.assertIn(SYMBOL_WARNING, meta["warnings"])
                self.assertEqual(meta["objects"], [{"kind": "symbol", "part": "word/document.xml",
                                                    "font": "Times New Roman", "char": code.upper()}])
        # Short and full-width codes name characters, as Word reads them.
        prose, meta = self.extract(f"<w:p>{symbol('41', 'Arial')}{symbol('ff21', 'Arial')}{symbol('e9', 'Arial')}</w:p>")
        self.assertEqual(prose, "AＡé\n")
        self.assert_text_only(meta)

    def test_tracked_changes_comments_notes_headers_and_text_boxes_read_the_text(self) -> None:
        body = (f'<w:p>{run("Old ")}<w:ins w:id="1" w:author="Ada">{run("New ")}{spelled("word")}</w:ins>'
                f'<w:del w:id="2" w:author="Ada"><w:r><w:delText>was </w:delText></w:r>{spelled("gone")}</w:del></w:p>'
                f'<w:p>{start("3")}{run("Rate ")}{spelled("holds")}{end("3")}</w:p>'
                + anchored("Box: ", modern_text_box(f"<w:p>{run('In ')}{spelled('box')}</w:p>"))
                + '<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'
                + '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>')
        extra = {
            "word/comments.xml": (f'<w:comments xmlns:w="{W}"><w:comment w:id="3" w:author="Ada">'
                                  f'<w:p>{run("Use ")}{spelled("this")}</w:p></w:comment></w:comments>'),
            "word/header1.xml": f'<w:hdr xmlns:w="{W}"><w:p>{run("Header ")}{spelled("text")}</w:p></w:hdr>',
            "word/footnotes.xml": (f'<w:footnotes xmlns:w="{W}"><w:footnote w:id="1"><w:p>{run("Note ")}'
                                   f'{spelled("text")}</w:p></w:footnote></w:footnotes>'),
        }
        relationships = (COMMENTS_REL + f'<Relationship Id="headerRef" Type="{R}/header" Target="header1.xml"/>'
                         f'<Relationship Id="footnotes" Type="{R}/footnotes" Target="footnotes.xml"/>')
        prose, meta = self.extract(body, extra=extra, relationships=relationships)
        for line in ("Old New word", "Rate holds", "In box", "Note text", "Header text"):
            self.assertIn(line, prose)
        self.assertNotIn("Unsupported", prose)
        self.assertNotIn("gone", prose)
        self.assert_text_only(meta)
        changes = [{key: entry[key] for key in ("kind", "text")} for entry in meta["review"] if entry["kind"] != "comment"]
        self.assertEqual(changes, [{"kind": "ins", "text": "New word"}, {"kind": "del", "text": "was gone"}])
        (comment,) = [entry for entry in meta["review"] if entry["kind"] == "comment"]
        self.assertEqual((comment["text"], comment["anchor"]), ("Use this", "Rate holds"))

    def test_equations_fields_hidden_text_and_formatting_treat_it_as_run_text(self) -> None:
        prose, meta = self.extract(f"<w:p>{equation(math_run('a+') + spelled('b') + math_run('=1'))}</w:p>")
        self.assertEqual(prose, "[Math: a+b=1]\n")
        self.assertFalse([w for w in meta["warnings"] if "sym" in w], meta["warnings"])
        # Inside a field nested in another field's code, it is hidden like a w:t.
        nested = ('<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r>'
                  '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>'
                  f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>{spelled("7")}<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                  f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>{run("Shown")}<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')
        self.assertEqual(self.extract(nested)[0], "Shown\n")
        # Hidden (w:vanish) text is included, as it is for w:t, with the same warning.
        hidden = '<w:r><w:rPr><w:vanish/></w:rPr><w:sym w:font="Arial" w:char="0078"/></w:r>'
        prose, meta = self.extract(f"<w:p>{run('Seen ')}{hidden}</w:p>")
        plain_prose, plain_meta = self.extract(f"<w:p>{run('Seen ')}<w:r><w:rPr><w:vanish/></w:rPr><w:t>x</w:t></w:r></w:p>")
        self.assertEqual((prose, meta["warnings"]), (plain_prose, plain_meta["warnings"]))
        # Struck and superscript symbols are formatting spans, like the same w:t text.
        struck = '<w:r><w:rPr><w:strike/></w:rPr><w:sym w:font="Arial" w:char="0078"/></w:r>'
        _, meta = self.extract(f"<w:p>{run('Value ')}{struck}</w:p>")
        _, plain_meta = self.extract(f"<w:p>{run('Value ')}<w:r><w:rPr><w:strike/></w:rPr><w:t>x</w:t></w:r></w:p>")
        self.assertEqual(meta["formatting"], plain_meta["formatting"])
        self.assertTrue(meta["formatting"])

    def test_a_deleted_table_row_of_spaces_is_not_visible_content(self) -> None:
        def row(content: str) -> str:
            return f'<w:tr><w:trPr><w:del w:id="9" w:author="Ada"/></w:trPr><w:tc><w:p>{content}</w:p></w:tc></w:tr>'

        def table(content: str) -> str:
            return f"<w:tbl><w:tr><w:tc>{paragraph('Kept.')}</w:tc></w:tr>{row(content)}</w:tbl>"

        for sym, text in ((spelled(" "), " "), (spelled("x"), "x"), ("<w:r><w:pict/></w:r>", "")):
            with self.subTest(sym=sym):
                as_symbol = self.outputs(table(sym))
                as_text = self.outputs(table(f'<w:r><w:t xml:space="preserve">{text}</w:t></w:r>' if text else ""))
                self.assertEqual(as_symbol, as_text)

    def test_an_empty_pict_shows_nothing(self) -> None:
        for pict in ("<w:pict/>", "<w:pict>  \n </w:pict>", "<w:lastRenderedPageBreak/><w:pict/>",
                     "<w:pict/><w:lastRenderedPageBreak/>"):
            with self.subTest(pict=pict):
                with_pict = self.outputs(f"<w:p>{run('Before ')}<w:r>{pict}</w:r>{run('after.')}</w:p>"
                                         f"<w:p><w:r>{pict}</w:r></w:p>{paragraph('Next.')}")
                without = self.outputs(f"<w:p>{run('Before ')}{run('after.')}</w:p><w:p/>{paragraph('Next.')}")
                self.assertEqual(with_pict, without)
        prose, meta = self.extract(f"<w:p>{run('Text ')}<w:r><w:pict/></w:r></w:p>")
        self.assertEqual(prose, "Text\n")
        self.assertFalse([w for w in meta["warnings"] if "pict" in w], meta["warnings"])
        self.assertEqual(meta["images"], [])
        self.assertNotIn("objects", meta)

    def test_a_pict_with_content_reads_as_before(self) -> None:
        contents = {
            "rect": f'<v:rect xmlns:v="{V}" style="width:10pt;height:10pt"/>',
            "shape": f'<v:shape xmlns:v="{V}" style="width:10pt;height:10pt"><v:fill/></v:shape>',
            "group": f'<v:group xmlns:v="{V}"><v:rect style="width:10pt"/><v:oval style="width:10pt"/></v:group>',
            "control": '<w:control r:id="missing" w:name="Box"/>',
            "unknown": '<w:future/>',
        }
        for name, content in contents.items():
            with self.subTest(name):
                prose, meta = self.extract(f"<w:p>{run('Figure ')}<w:r><w:pict>{content}</w:pict></w:r></w:p>")
                self.assertNotEqual(prose, "Figure\n")
                self.assertIn("[", prose)

    @unittest.skipIf(shutil.which("soffice") is None, "needs LibreOffice (soffice)")
    def test_a_libreoffice_round_trip_reviews_clean(self) -> None:
        root = Path(self.temp.name)
        word = root / "word.docx"
        body = (f"<w:p>{run('Madde: ')}{spelled('Bu tara')}{spelled(chr(0x131) + chr(0x15F) + chr(0x11F) + ' son.')}</w:p>"
                f"<w:p>{run('Line ')}<w:r><w:pict/></w:r>{run('ends.')}</w:p>"
                f"<w:p><w:r><w:lastRenderedPageBreak/><w:pict/></w:r>{run('Alone.')}</w:p>")
        make_docx(word, body, extra={"word/fontTable.xml": font_table(("Times New Roman", "A2"))},
                  relationships=FONT_TABLE_REL)
        out = root / "out"
        subprocess.run(["soffice", f"-env:UserInstallation={(root / 'profile').as_uri()}", "--headless",
                        "--convert-to", "docx", "--outdir", str(out), str(word)],
                       capture_output=True, timeout=180, check=True)
        from pilcrow.extract import extract

        original = extract(word)
        self.assertEqual(original.prose, "Madde: Bu taraışğ son.\n\nLine ends.\n\nAlone.\n")
        self.assertEqual(extract(out / "word.docx").prose, original.prose)
        env = {**os.environ, "PYTHONPATH": str(PROJECT / "src")}
        result = subprocess.run([sys.executable, "-m", "pilcrow", "review", str(word), str(out / "word.docx")],
                                capture_output=True, text=True, timeout=60, cwd=root, env=env)
        self.assertIn("Prose: no changes", result.stdout, result.stderr)
        self.assertNotIn("Unsupported", result.stdout)
        self.assertNotIn("Warnings", result.stdout)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)


class FormFieldTextTests(unittest.TestCase):
    """Legacy checkbox and dropdown form fields' state as prose, read in process."""

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-forms-")
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "essay.docx"

    def extract(self, body: str, **options: Any) -> tuple[str, dict[str, Any]]:
        from pilcrow.extract import extract

        make_docx(self.path, body, **options)
        result = extract(self.path)
        return result.prose, result.metadata

    def test_repro_reads_the_answers_in_place(self) -> None:
        def form(checked: str, result: str) -> str:
            return (f"<w:p>{run('Agree: ')}{checkbox(checked)}{run(' Terms: ')}"
                    f"{dropdown('Net 30', 'Net 60', result=result)}</w:p>")

        self.assertEqual(self.extract(form("0", "0"))[0], "Agree: ☐ Terms: Net 30\n")
        prose, meta = self.extract(form("1", "1"))
        self.assertEqual(prose, "Agree: ☒ Terms: Net 60\n")
        self.assertEqual(meta["fields"], [checkbox_entry(True), {
            "command": "FORMDROPDOWN", "sha256": hashlib.sha256(b"FORMDROPDOWN").hexdigest(),
            "part": "word/document.xml", "form": dropdown_form(["Net 30", "Net 60"], "Net 60")}])

    def test_checkbox_glyph_follows_the_recorded_state(self) -> None:
        cases = [
            (checkbox("1", "0"), True), (checkbox("0", "1"), False), (checkbox("", "0"), True),
            (checkbox("true", None), True), (checkbox("off", None), False),
            (checkbox(None, "1"), True), (checkbox(None, "0"), False), (checkbox(None, ""), True),
            (checkbox(None, None), False), (checkbox("0", name=None), False),
        ]
        for xml, checked in cases:
            with self.subTest(xml=xml):
                prose, meta = self.extract(f"<w:p>{run('Box: ')}{xml}</w:p>")
                self.assertEqual(meta["fields"][0]["form"]["checked"], checked)
                self.assertEqual(prose, "Box: " + ("☒" if checked else "☐") + "\n")

    def test_dropdown_shows_its_selected_entry_or_nothing(self) -> None:
        cases = [
            (dropdown("Yes", "No", result=None), "Yes"),
            (dropdown("Yes", "No", result=None, default="1"), "No"),
            (dropdown("Yes", "No", result="1", default="0"), "No"),
            (dropdown("Yes", "No", result="+01"), "No"),
            (dropdown("Yes", "No", result="2"), None),
            (dropdown("Yes", "No", result="-1"), None),
            (dropdown("Yes", "No", result="first"), None),
            (dropdown("Yes", "No", result=None, default="5"), None),
            (dropdown(result="0"), None),
            # The entry's text as it is: Markdown characters stay, as other prose does.
            (dropdown("*Yes*", "Net  30", result="1"), "Net 30"),
        ]
        for xml, selected in cases:
            with self.subTest(xml=xml):
                prose, meta = self.extract(f"<w:p>{run('Choice: ')}{xml}{run(' end')}</w:p>")
                self.assertEqual(meta["fields"][0]["form"]["selected"] is None, selected is None)
                self.assertEqual(prose, f"Choice: {selected} end\n" if selected else "Choice: end\n")
        prose, _ = self.extract(f"<w:p>{dropdown('*Yes*', result='0')}</w:p>")
        self.assertEqual(prose, "*Yes*\n")

    def test_text_form_fields_are_unchanged(self) -> None:
        text_input = form_field("FORMTEXT", '<w:textInput><w:default w:val="0"/></w:textInput>', "1200", name="Rent")
        prose, meta = self.extract(f"<w:p>{run('Rent: ')}{text_input}{run(' per month.')}</w:p>")
        self.assertEqual(prose, "Rent: 1200 per month.\n")
        self.assertNotIn("form", meta["fields"][0])
        self.assertNotIn(FORM_FIELD_NOTE, meta["warnings"])

    def test_tracked_changes_and_other_stories(self) -> None:
        extra = {
            "word/header1.xml": f'<w:hdr xmlns:w="{W}"><w:p>{run("Header ")}{checkbox("1", name="InHeader")}</w:p></w:hdr>',
            "word/footnotes.xml": (f'<w:footnotes xmlns:w="{W}"><w:footnote w:id="1"><w:p>{run("Note ")}'
                                   f'{dropdown("A", "B", result="1", name="InNote")}</w:p></w:footnote></w:footnotes>'),
        }
        relationships = (f'<Relationship Id="headerRef" Type="{R}/header" Target="header1.xml"/>'
                         f'<Relationship Id="footnotes" Type="{R}/footnotes" Target="footnotes.xml"/>')
        body = (anchored("Boxed:", modern_text_box(f"<w:p>{run('In box ')}{checkbox('1', name='InBox')}</w:p>"))
                + f'<w:p>{run("Inserted ")}<w:ins w:id="1" w:author="Ben">{checkbox("1", name="Inserted")}</w:ins></w:p>'
                + f'<w:p>{run("Kept.")}<w:del w:id="2" w:author="Ben">{checkbox("1", name="Deleted")}'
                + f'{dropdown("Gone", name="DeletedDrop")}</w:del></w:p>'
                + '<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'
                + '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>')
        prose, meta = self.extract(body, extra=extra, relationships=relationships)
        # An insertion's field renders, as in the accepted view; a deletion's renders nothing.
        self.assertIn("In box ☒", prose)
        self.assertIn("Inserted ☒\n", prose)
        self.assertIn("\nKept.\n", prose)
        self.assertNotIn("Gone", prose)
        self.assertIn("Note B", prose)
        self.assertIn("Header ☒", prose)
        self.assertEqual(len(meta["fields"]), 4)

    def test_a_comment_anchor_over_a_form_field_holds_its_text(self) -> None:
        body = (f'<w:p>{start("1")}{run("Agree: ")}{checkbox("1")}{run(" Terms: ")}'
                f'{dropdown("Net 30", "Net 60", result="1")}{end("1")}</w:p>')
        _, meta = self.extract(body, extra={"word/comments.xml": comments_part({"1": "Confirm."})},
                               relationships=COMMENTS_REL)
        (comment,) = meta["review"]
        self.assertEqual(comment["anchor"], "Agree: ☒ Terms: Net 60")

    def test_an_unselected_alternate_copy_shows_no_state(self) -> None:
        def copy(text: str) -> str:
            return f"<w:p>{run(text)}{checkbox('1')}{dropdown('Yes', result='0')}</w:p>"

        body = (f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="w14">{copy("Chosen ")}</mc:Choice>'
                f'<mc:Fallback>{copy("Fallback ")}</mc:Fallback></mc:AlternateContent>')
        prose, _ = self.extract(body)
        self.assertEqual(prose, "Chosen ☒Yes\n\nFallback\n")

    def test_result_runs_of_a_checkbox_keep_their_text(self) -> None:
        # Word writes none, but any that are present render as before, after the state.
        data = '<w:checkBox><w:sizeAuto/><w:default w:val="1"/></w:checkBox>'
        prose, _ = self.extract(f"<w:p>{run('Box: ')}{form_field('FORMCHECKBOX', data, 'X', name='Check1')}</w:p>")
        self.assertEqual(prose, "Box: ☒X\n")

    def test_sentences_split_around_the_state_as_in_any_prose(self) -> None:
        body = (f"<w:p>{run('I agree ')}{checkbox('1')}{run('. Payment is ')}"
                f"{dropdown('due. Net 30', result='0')}{run(' days.')}</w:p>")
        prose, _ = self.extract(body)
        self.assertEqual(prose, "I agree ☒.\nPayment is due.\nNet 30 days.\n")

    def test_documents_without_a_legacy_checkbox_or_dropdown_keep_their_companions(self) -> None:
        # Pinned from the companions Pilcrow wrote before legacy form fields had prose, re-pinned
        # when its PAGE field's result became [PAGE] (#96).
        text_input = form_field("FORMTEXT", '<w:textInput><w:default w:val="0"/></w:textInput>', "1200", name="Rent")
        body = (paragraph("Lease terms. The Tenant pays rent monthly.")
                + f"<w:p>{run('Rent: ')}{text_input}{run(' per month.')}</w:p>"
                + '<w:p><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
                '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>3</w:t></w:r>'
                '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
                + f'<w:p>{start("1")}{run("Commented passage.")}{end("1")}</w:p>'
                + f'<w:p>{run("Kept ")}<w:ins w:id="5" w:author="Ada">{run("inserted")}</w:ins>'
                '<w:del w:id="6" w:author="Ada"><w:r><w:delText>gone</w:delText></w:r></w:del></w:p>')
        from pilcrow.extract import extract

        make_docx(self.path, body, extra={"word/comments.xml": comments_part({"1": "Please check."})},
                  relationships=COMMENTS_REL)
        outputs = extract(self.path).outputs()
        self.assertEqual({name: hashlib.sha256(data).hexdigest() for name, data in outputs.items()}, {
            ".prose.md": "d7c7aa5dfcc99ed84bffb708326983cb3e6de44dcab482de4ed0bc1c4cc509bf",
            ".meta.json": "1e298a830183ead7399d966f37aa6591371d85f45e2cf805b01dfc93bf91f33b",
        })


DIAGRAM_NOTE = ("SmartArt diagram text is shown as an outline in [Diagram] blocks after its anchoring paragraph; "
                "layout, shapes and formatting are not shown, and the diagram's data part is fingerprinted in objects.")
DIAGRAM_UNREACHED_NOTE = ("Some SmartArt diagram text is not connected to the diagram's outline; "
                          "it is shown at the top level after the outline.")
UNSUPPORTED_DRAWING = "Unsupported drawing: content is not rendered in prose; inspect the DOCX in Word."
DIAGRAM_RELS = (rel("dgmData", "diagramData", "diagrams/data1.xml") + rel("dgmLayout", "diagramLayout", "diagrams/layout1.xml")
                + rel("dgmStyle", "diagramQuickStyle", "diagrams/quickStyle1.xml")
                + rel("dgmColors", "diagramColors", "diagrams/colors1.xml"))
PLAN = outline(("1", "0", "Plan"), ("2", "1", "Gather requirements"), ("3", "1", "Draft the outline"), ("4", "0", "Review"))
PLAN_BLOCK = "[Diagram]\n\n- Plan\n  - Gather requirements\n  - Draft the outline\n- Review\n\n[/Diagram]"


def diagram_parts(data: str, name: str = "word/diagrams/data1.xml") -> dict[str, str]:
    """A SmartArt diagram's data part holding ``data``, with its formatting parts."""
    return {name: data, "word/diagrams/layout1.xml": "<layout/>", "word/diagrams/quickStyle1.xml": "<quickStyle/>",
            "word/diagrams/colors1.xml": "<colors/>"}


class DiagramTextTests(unittest.TestCase):
    """SmartArt diagram text as [Diagram] outline blocks in prose, read in process."""

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-diagram-")
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "essay.docx"

    def extract(self, body: str, data: str | None = PLAN, *, extra: dict[str, str] | None = None,
                relationships: str = DIAGRAM_RELS) -> tuple[str, dict[str, Any]]:
        from pilcrow.extract import extract

        parts = {} if data is None else diagram_parts(data)
        parts.update(extra or {})
        make_docx(self.path, body, extra=parts, relationships=relationships)
        result = extract(self.path)
        return result.prose, result.metadata

    def outline(self, data: str) -> str:
        """The prose of one paragraph anchoring one diagram with ``data``."""
        prose, _ = self.extract(anchored("Steps:", smartart("dgmData")), data)
        return prose

    def test_a_diagram_renders_its_outline_after_its_anchoring_paragraph(self) -> None:
        prose, meta = self.extract(anchored("Steps:", smartart("dgmData")) + paragraph("After."))
        self.assertEqual(prose, f"Steps:\n\n{PLAN_BLOCK}\n\nAfter.\n")
        self.assertIn(DIAGRAM_NOTE, meta["warnings"])
        self.assertNotIn(UNSUPPORTED_DRAWING, meta["warnings"])
        self.assertNotIn(DIAGRAM_UNREACHED_NOTE, meta["warnings"])
        # The fingerprint is still the data part's hash, as before diagrams had prose.
        self.assertEqual(meta["objects"], [part_entry("diagram", PLAN)])
        # The data part is supported; its formatting parts are still not read.
        unrendered = [wn for wn in meta["warnings"] if wn.startswith("Unrendered package part")]
        self.assertEqual(unrendered, [f"Unrendered package part: word/diagrams/{name}.xml; changes to its content are not compared."
                                      for name in ("colors1", "layout1", "quickStyle1")])
        # A drawing directly in the body, and one between runs, render the same block.
        self.assertEqual(self.extract(smartart("dgmData"))[0], PLAN_BLOCK + "\n")
        prose, _ = self.extract(f'<w:p>{run("Before ")}<w:r>{smartart("dgmData")}</w:r>{run(" after.")}</w:p>')
        self.assertEqual(prose, f"Before after.\n\n{PLAN_BLOCK}\n")

    def test_node_text_joins_paragraphs_runs_fields_and_breaks_and_splits_sentences(self) -> None:
        point = ('<dgm:pt modelId="1"><dgm:t><a:bodyPr/><a:p><a:r><a:t>Gather </a:t></a:r><a:r><a:t> data</a:t></a:r>'
                 '<a:br/><a:r><a:t>now</a:t></a:r></a:p><a:p><a:endParaRPr/></a:p><a:p><a:fld id="{1}" type="slidenum">'
                 '<a:t>7</a:t></a:fld><a:r><a:t>\n  times</a:t></a:r></a:p></dgm:t></dgm:pt>')
        data = diagram_data(dgm_point("0", kind="doc") + point + dgm_point("2", "Check the data. Then publish it."),
                            dgm_cxn("0", "1") + dgm_cxn("1", "2"))
        self.assertEqual(self.outline(data), "Steps:\n\n[Diagram]\n\n- Gather data now 7 times\n"
                                             "  - Check the data.\n    Then publish it.\n\n[/Diagram]\n")

    def test_siblings_follow_src_ord_then_connection_order(self) -> None:
        points = dgm_point("0", kind="doc") + "".join(dgm_point(n, n) for n in "ABC")
        data = diagram_data(points, dgm_cxn("0", "A", 1) + dgm_cxn("0", "B", 0) + dgm_cxn("0", "C", 0))
        self.assertEqual(self.outline(data), "Steps:\n\n[Diagram]\n\n- B\n- C\n- A\n\n[/Diagram]\n")
        reordered = outline(("1", "0", "Plan"), ("3", "1", "Draft the outline"), ("2", "1", "Gather requirements"),
                            ("4", "0", "Review"))
        self.assertEqual(self.outline(reordered), "Steps:\n\n[Diagram]\n\n- Plan\n  - Draft the outline\n"
                                                  "  - Gather requirements\n- Review\n\n[/Diagram]\n")

    def test_cycles_and_self_loops_terminate_without_duplicates(self) -> None:
        points = dgm_point("0", kind="doc") + dgm_point("1", "One") + dgm_point("2", "Two")
        data = diagram_data(points, dgm_cxn("0", "1") + dgm_cxn("1", "1") + dgm_cxn("1", "2") + dgm_cxn("2", "1", 0)
                            + dgm_cxn("2", "0", 1) + dgm_cxn("2", "2", 2) + dgm_cxn("0", "2", 1))
        self.assertEqual(self.outline(data), "Steps:\n\n[Diagram]\n\n- One\n  - Two\n\n[/Diagram]\n")

    def test_unreached_points_follow_the_outline_with_one_warning(self) -> None:
        points = (dgm_point("0", kind="doc") + dgm_point("5", "Loose") + dgm_point("1", "Plan")
                  + dgm_point("3", "Cycle A") + dgm_point("4", "Cycle B") + dgm_point("6"))
        data = diagram_data(points, dgm_cxn("0", "1") + dgm_cxn("3", "4") + dgm_cxn("4", "3") + dgm_cxn("0", "9"))
        prose, meta = self.extract(anchored("Steps:", smartart("dgmData")), data)
        self.assertEqual(prose, "Steps:\n\n[Diagram]\n\n- Plan\n- Loose\n- Cycle A\n- Cycle B\n\n[/Diagram]\n")
        self.assertEqual([wn for wn in meta["warnings"] if "SmartArt" in wn], [DIAGRAM_NOTE, DIAGRAM_UNREACHED_NOTE])
        # Without a doc point nothing is reached: every point is shown, in point-list order.
        data = diagram_data(dgm_point("2", "Second") + dgm_point("1", "First"), dgm_cxn("1", "2"))
        prose, meta = self.extract(anchored("Steps:", smartart("dgmData")), data)
        self.assertEqual(prose, "Steps:\n\n[Diagram]\n\n- Second\n- First\n\n[/Diagram]\n")
        self.assertIn(DIAGRAM_UNREACHED_NOTE, meta["warnings"])
        # A fully connected diagram has no such warning.
        self.assertNotIn(DIAGRAM_UNREACHED_NOTE, self.extract(anchored("Steps:", smartart("dgmData")))[1]["warnings"])

    def test_only_node_and_assistant_points_hold_prose(self) -> None:
        # PLAN's transition and presentation points have text ("TRANS", "PRES") that is never shown.
        self.assertNotIn("TRANS", self.outline(PLAN))
        self.assertNotIn("PRES", self.outline(PLAN))
        points = (dgm_point("0", "Doc text", kind="doc") + dgm_point("1", "Lead", kind="node")
                  + dgm_point("2", "Helper", kind="asst") + dgm_point("3", kind="asst") + dgm_point("4", "Loose pres", kind="pres"))
        data = diagram_data(points, dgm_cxn("0", "1") + dgm_cxn("1", "2") + dgm_cxn("1", "3", 1))
        self.assertEqual(self.outline(data), "Steps:\n\n[Diagram]\n\n- Lead\n  - Helper\n\n[/Diagram]\n")

    def test_deep_nesting_renders_without_recursion(self) -> None:
        count = 10_000
        points = dgm_point("0", kind="doc") + "".join(dgm_point(str(n), f"Node {n}") for n in range(1, count + 1))
        connections = "".join(dgm_cxn(str(n), str(n + 1)) for n in range(count))
        prose = self.outline(diagram_data(points, connections))
        lines = prose.split("\n\n")[2].split("\n")
        self.assertEqual(len(lines), count)
        self.assertEqual(lines[:2], ["- Node 1", "  - Node 2"])
        # Indentation stops growing at 20 levels, as for list items.
        self.assertEqual(lines[20:22], ["  " * 20 + "- Node 21", "  " * 20 + "- Node 22"])
        self.assertEqual(lines[-1], "  " * 20 + f"- Node {count}")

    def test_without_readable_text_a_diagram_keeps_its_placeholder(self) -> None:
        placeholder = "Steps:[Unsupported drawing]\n"
        body = anchored("Steps:", smartart("dgmData"))
        for name, data, relationships in (
            ("no relationship", PLAN, ""),
            ("no part", None, DIAGRAM_RELS),
            ("external", PLAN, rel("dgmData", "diagramData", "https://example.invalid/data.xml", external=True)),
            ("no text-bearing points", diagram_data(dgm_point("0", kind="doc") + dgm_point("1", "Trans", kind="parTrans")), DIAGRAM_RELS),
            ("not a data model", "<dataModel/>", DIAGRAM_RELS),
            ("no point list", diagram_data("").replace("<dgm:ptLst></dgm:ptLst>", ""), DIAGRAM_RELS),
        ):
            with self.subTest(name=name):
                prose, meta = self.extract(body, data, relationships=relationships)
                self.assertEqual(prose, placeholder)
                self.assertIn(UNSUPPORTED_DRAWING, meta["warnings"])
                self.assertNotIn(DIAGRAM_NOTE, meta["warnings"])
        # Text-bearing points whose text is empty: an empty diagram, like an empty text box.
        self.assertEqual(self.outline(outline(("1", "0", ""), ("2", "1", ""))),
                         "Steps:\n\n[Diagram]\n\n(empty)\n\n[/Diagram]\n")

    def test_a_drawing_that_also_holds_a_picture_keeps_its_placeholder(self) -> None:
        shared = graphic(DGM, f'<dgm:relIds xmlns:dgm="{DGM}" r:dm="dgmData"/><pic:pic xmlns:pic="{PIC}"><pic:blipFill>'
                              '<a:blip r:embed="img"/></pic:blipFill></pic:pic>')
        prose, meta = self.extract(anchored("Steps:", shared), extra={"word/media/image1.png": "png"},
                                   relationships=DIAGRAM_RELS + image_rel("img", "media/image1.png"))
        self.assertEqual(prose, f"Steps:[Unsupported drawing]\n\n{PLAN_BLOCK}\n")
        self.assertIn(UNSUPPORTED_DRAWING, meta["warnings"])

    def test_diagrams_render_where_anchored_and_not_from_deletions_or_unselected_copies(self) -> None:
        header = f'<w:hdr xmlns:w="{W}" xmlns:r="{R}">{anchored("Head:", smartart("hd"))}</w:hdr>'
        header_rels = f'<Relationships xmlns="{PKG_R}">{rel("hd", "diagramData", "diagrams/data2.xml")}</Relationships>'
        body = (anchored("Box:", modern_text_box(anchored("Inside:", smartart("dgmData"))))
                + '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>')
        head = outline(("1", "0", "Header node"))
        prose, meta = self.extract(body, extra={"word/header1.xml": header, "word/_rels/header1.xml.rels": header_rels,
                                                "word/diagrams/data2.xml": head},
                                   relationships=DIAGRAM_RELS + rel("headerRef", "header", "header1.xml"))
        self.assertEqual(prose, "[Header]\n\nHead:\n\n[Diagram]\n\n- Header node\n\n[/Diagram]\n\n[/Header]\n\n"
                                f"Box:\n\n[Text box]\n\nInside:\n\n{PLAN_BLOCK}\n\n[/Text box]\n")
        self.assertEqual(meta["objects"], [part_entry("diagram", PLAN), part_entry("diagram", head, "header")])
        # A diagram in a tracked deletion is not in the accepted view.
        deleted = f'<w:p>{run("Kept.")}<w:del w:id="1" w:author="Ada"><w:r>{smartart("dgmData")}</w:r></w:del></w:p>'
        prose, meta = self.extract(deleted)
        self.assertEqual(prose, "Kept.\n")
        self.assertNotIn("objects", meta)
        # Every compatibility copy's prose is read, but a diagram renders only from the chosen one.
        block = (f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="c14">{anchored("Chosen:", smartart("dgmData"))}'
                 f'</mc:Choice><mc:Fallback>{anchored("Other:", smartart("dgmData"))}</mc:Fallback></mc:AlternateContent>')
        prose, meta = self.extract(block)
        self.assertEqual(prose, f"Chosen:\n\n{PLAN_BLOCK}\n\nOther:[Unsupported drawing]\n")
        self.assertEqual(meta["objects"], [part_entry("diagram", PLAN)])
        # A diagram in a comment is neither rendered nor recorded.
        comments = (f'<w:comments xmlns:w="{W}" xmlns:r="{R}"><w:comment w:id="1" w:author="Ada">'
                    f'{anchored("Note:", smartart("dgmData"))}</w:comment></w:comments>')
        prose, meta = self.extract(f'<w:p>{start("1")}{run("Text.")}{end("1")}</w:p>', extra={"word/comments.xml": comments},
                                   relationships=DIAGRAM_RELS + COMMENTS_REL)
        self.assertEqual(prose, "Text.\n")
        self.assertNotIn("objects", meta)

    def test_a_diagram_part_referenced_twice_renders_twice(self) -> None:
        prose, meta = self.extract(anchored("One:", smartart("dgmData")) + anchored("Two:", smartart("dgmData")))
        self.assertEqual(prose, f"One:\n\n{PLAN_BLOCK}\n\nTwo:\n\n{PLAN_BLOCK}\n")
        self.assertEqual(meta["objects"], [part_entry("diagram", PLAN)] * 2)

    def test_editing_a_node_changes_only_its_line(self) -> None:
        before = self.outline(PLAN)
        after = self.outline(outline(("1", "0", "Plan"), ("2", "1", "Gather needs"), ("3", "1", "Draft the outline"),
                                     ("4", "0", "Review")))
        changed = [(old, new) for old, new in zip(before.split("\n"), after.split("\n"), strict=True) if old != new]
        self.assertEqual(changed, [("  - Gather requirements", "  - Gather needs")])

    def test_documents_without_smartart_keep_their_companions(self) -> None:
        # Pinned from the companions Pilcrow wrote before diagrams had prose: charts, embedded
        # objects, imported chunks, text boxes (one grouped with a picture), images, equations
        # and WordArt, in the body and a header.
        header = f'<w:hdr xmlns:w="{W}" xmlns:r="{R}">{anchored("Head:", chart("hc"))}</w:hdr>'
        header_rels = f'<Relationships xmlns="{PKG_R}">{rel("hc", "chart", "charts/chart1.xml")}</Relationships>'
        body = (paragraph("Intro. Second sentence.")
                + f'<w:p>{run("Results: ")}<w:r>{chart("chart")}</w:r><w:r>{ole_object("ole")}</w:r></w:p>{alt_chunk("chunk")}'
                + anchored("Box:", modern_text_box(paragraph("Inside the box."), picture=True))
                + anchored("Shape:", drawing_text_box(paragraph("Drawn.") + anchored("Chart:", chart("chart"))))
                + f'<w:p>{equation(energy())}</w:p><w:p><w:r>{vml_wordart("SALE")}</w:r></w:p>'
                + anchored("Figure:", picture("img")) + smartart("nowhere")
                + '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>')
        parts = {name: data for name, data in object_parts().items() if not name.startswith("word/diagrams/")}
        relationships = (rel("chart", "chart", "charts/chart1.xml") + rel("ole", "package", "embeddings/Microsoft_Excel_Worksheet.xlsx")
                         + rel("chunk", "aFChunk", "afchunk.htm") + image_rel("img", "media/image1.png")
                         + image_rel("image1", "media/image1.png") + rel("headerRef", "header", "header1.xml"))
        from pilcrow.extract import extract

        make_docx(self.path, body, extra={**parts, "word/media/image1.png": "png bytes", "word/header1.xml": header,
                                          "word/_rels/header1.xml.rels": header_rels}, relationships=relationships)
        outputs = extract(self.path).outputs()
        self.assertEqual({name: hashlib.sha256(data).hexdigest() for name, data in outputs.items()}, {
            # Metadata re-pinned when charts got a canonical hash and recognised drawings stopped
            # warning about their wrapper markup (#77); the prose did not move. Prose re-pinned when
            # pictures got prose lines (#132): only the figure's line moved; the grouped picture
            # keeps its placeholder, so the metadata did not move.
            ".prose.md": "7e61c881f83587d7641c7bcd35d3932e412fe69d6436b23aa2af0dd089741dbc",
            ".meta.json": "6d3bf1992632c68f4da73fbb946dee6e112f53503cf71b68d51e324bd7e8a30f",
        })



CHART_NOTE = ("Chart titles, axis titles, series names and text categories are shown in [Chart] blocks after "
              "their anchoring paragraph, from the chart's cached values; data values, numeric categories, "
              "data labels and formatting are not shown, and the chart part is fingerprinted in objects.")
CHART_REL = rel("chart", "chart", "charts/chart1.xml")


class ChartTextTests(unittest.TestCase):
    """Chart labels as [Chart] blocks in prose, read in process."""

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-chart-")
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "essay.docx"

    def extract(self, body: str, data: str | None = None, *, extra: dict[str, str] | None = None,
                relationships: str = CHART_REL) -> tuple[str, dict[str, Any]]:
        from pilcrow.extract import extract

        parts = chart_parts(quarterly() if data is None else data)
        parts.update(extra or {})
        make_docx(self.path, body, extra=parts, relationships=relationships)
        result = extract(self.path)
        return result.prose, result.metadata

    def block(self, data: str) -> str:
        """The prose of one paragraph anchoring one chart with part ``data``."""
        prose, _ = self.extract(anchored("Figure:", chart("chart")), data)
        return prose

    def labels(self, plot: str, title: str | None = None, **options: str) -> list[str]:
        """The label lines of a chart with ``plot`` and ``title``; [] when it keeps its placeholder."""
        prose = self.block(chart_space(plot, title, **options))
        if "[Chart]" not in prose:
            self.assertEqual(prose, "Figure:[Unsupported drawing]\n")
            return []
        return prose.split("\n\n")[2].split("\n")

    def test_a_chart_renders_its_labels_after_its_anchoring_paragraph(self) -> None:
        prose, meta = self.extract(anchored("Figure:", chart("chart")) + paragraph("After."))
        self.assertEqual(prose, f"Figure:\n\n{QUARTERLY_BLOCK}\n\nAfter.\n")
        self.assertIn(CHART_NOTE, meta["warnings"])
        self.assertNotIn(UNSUPPORTED_DRAWING, meta["warnings"])
        # The fingerprint is still the chart part's hash, as before charts had prose.
        self.assertEqual(meta["objects"], [chart_entry(quarterly())])
        # The chart part is supported; its embedded workbook is still not read.
        unrendered = [wn for wn in meta["warnings"] if wn.startswith("Unrendered package part")]
        self.assertEqual(unrendered, ["Unrendered package part: word/embeddings/chart_workbook.xlsx; "
                                      "changes to its content are not compared."])
        # A drawing directly in the body, and one between runs, render the same block.
        self.assertEqual(self.extract(chart("chart"))[0], QUARTERLY_BLOCK + "\n")
        prose, _ = self.extract(f'<w:p>{run("Before ")}<w:r>{chart("chart")}</w:r>{run(" after.")}</w:p>')
        self.assertEqual(prose, f"Before after.\n\n{QUARTERLY_BLOCK}\n")

    def test_labels_read_rich_text_cached_strings_and_literals(self) -> None:
        rich = ('<c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Sales </a:t></a:r><a:r><a:t> by</a:t></a:r><a:br/>'
                '<a:r><a:t>region</a:t></a:r></a:p><a:p><a:endParaRPr/></a:p><a:p><a:fld id="{1}" type="datetime">'
                '<a:t>2026</a:t></a:fld><a:r><a:t>\n  final</a:t></a:r></a:p></c:rich></c:tx>')
        literal = "<c:tx><c:v>  Plan\tA </c:v></c:tx>"
        plot = (f"<c:lineChart>{chart_series(chart_cached('North', 'East'))}{chart_series(literal)}"
                f"{chart_series(chart_rich('Rich', 'name'))}</c:lineChart>"
                + chart_axis("valAx", chart_cached("Units sold")))
        self.assertEqual(self.labels(plot, rich), ["Title: Sales by region 2026 final", "Axis title: Units sold",
                                                   "Series: North East", "Series: Plan A", "Series: Rich name"])
        # A title linked to a cell reads its cached string.
        self.assertEqual(self.labels("<c:pieChart/>", chart_cached("Linked title")), ["Title: Linked title"])

    def test_no_title_line_when_the_title_is_absent_or_automatic(self) -> None:
        plot = f"<c:pieChart>{chart_series(chart_cached('Share'))}</c:pieChart>"
        # Office ignores c:autoTitleDeleted when a c:title is present, so the title shows either way.
        for name, deleted in (("not deleted", ' val="0"'), ("deleted", ' val="1"'), ("deleted, no val", "")):
            with self.subTest(name=name):
                self.assertEqual(self.labels(plot, chart_rich("Shown"), deleted=deleted), ["Title: Shown", "Series: Share"])
        self.assertEqual(self.labels(plot, deleted=' val="1"'), ["Series: Share"])
        # No c:title, and a c:title without text (Word draws the series name): no title line.
        self.assertEqual(self.labels(plot), ["Series: Share"])
        self.assertEqual(self.labels(plot, ""), ["Series: Share"])

    def test_axis_titles_follow_document_order(self) -> None:
        plot = ("<c:surfaceChart/>" + chart_axis("dateAx", chart_rich("Month")) + chart_axis("valAx", "", "2")
                + chart_axis("serAx", chart_rich("Depth"), "3") + chart_axis("catAx", chart_rich("Site"), "4")
                + '<c:spPr><c:title/></c:spPr>')
        self.assertEqual(self.labels(plot), ["Axis title: Month", "Axis title: Depth", "Axis title: Site"])

    def test_series_follow_document_order_across_chart_groups(self) -> None:
        plot = (f"<c:barChart>{chart_series(chart_cached('Bars'))}{chart_series()}</c:barChart>"
                f"<c:lineChart>{chart_series(chart_cached('Trend'))}</c:lineChart>"
                f"<c:scatterChart>{chart_series(chart_rich('Points'))}</c:scatterChart>")
        self.assertEqual(self.labels(plot), ["Series: Bars", "Series: Trend", "Series: Points"])

    def test_shared_categories_are_listed_once_and_others_per_series(self) -> None:
        months = chart_categories("Jan", "Feb")
        numeric = "<c:cat><c:numRef><c:f>Sheet1!$A$2</c:f><c:numCache><c:pt idx='0'><c:v>2025</c:v></c:pt></c:numCache></c:numRef></c:cat>"
        shared = (f"<c:barChart>{chart_series(chart_cached('A'), months)}{chart_series(chart_cached('B'), numeric)}"
                  f"{chart_series(chart_cached('C'), months)}</c:barChart>")
        self.assertEqual(self.labels(shared), ["Series: A", "Series: B", "Series: C", "Category: Jan", "Category: Feb"])
        differing = (f"<c:barChart>{chart_series(chart_cached('A'), months)}{chart_series('', chart_categories('Mar'))}"
                     f"{chart_series(chart_cached('C'), numeric)}{chart_series(chart_cached('D'), chart_categories('Feb', 'Jan'))}"
                     "</c:barChart>")
        self.assertEqual(self.labels(differing), ["Series: A", "Category: Jan", "Category: Feb", "Category: Mar",
                                                  "Series: C", "Series: D", "Category: Feb", "Category: Jan"])
        # Categories without any series name still give the chart a block.
        self.assertEqual(self.labels(f"<c:barChart>{chart_series('', months)}</c:barChart>"), ["Category: Jan", "Category: Feb"])

    def test_category_points_follow_idx_and_literals_count(self) -> None:
        unordered = ('<c:cat><c:strRef><c:f>x</c:f><c:strCache><c:ptCount val="5"/><c:pt idx="2"><c:v>Third</c:v></c:pt>'
                     '<c:pt idx="0"><c:v> First </c:v></c:pt><c:pt idx="1"><c:v/></c:pt><c:pt idx="2"><c:v>Again</c:v></c:pt>'
                     '<c:pt idx="x"><c:v>Bad</c:v></c:pt><c:pt idx="10"><c:v>Last</c:v></c:pt></c:strCache></c:strRef></c:cat>')
        self.assertEqual(self.labels(f"<c:barChart>{chart_series('', unordered)}</c:barChart>"),
                         ["Category: First", "Category: Third", "Category: Last"])
        literal = f"<c:cat><c:strLit>{str_points('North', 'South')}</c:strLit></c:cat>"
        self.assertEqual(self.labels(f"<c:barChart>{chart_series('', literal)}</c:barChart>"),
                         ["Category: North", "Category: South"])

    def test_multi_level_categories_join_outermost_to_innermost(self) -> None:
        def level(*points: tuple[int, str]) -> str:
            return "<c:lvl>" + "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in points) + "</c:lvl>"

        multi = ('<c:cat><c:multiLvlStrRef><c:f>Sheet1!$A$2:$B$5</c:f><c:multiLvlStrCache><c:ptCount val="4"/>'
                 + level((0, "Q1"), (1, "Q2"), (2, "Q1"), (3, "Q2")) + level((0, "2025"), (2, "2026"))
                 + level((0, "Plan")) + "</c:multiLvlStrCache></c:multiLvlStrRef></c:cat>")
        # Each outer label is shown once, on the first category of its group, as Word stores it.
        self.assertEqual(self.labels(f"<c:barChart>{chart_series(chart_cached('Units'), multi)}</c:barChart>"), [
            "Series: Units", "Category: Plan / 2025 / Q1", "Category: Q2", "Category: 2026 / Q1", "Category: Q2"])
        # Empty points add nothing, and an index only an outer level holds is a category of its own.
        sparse = ('<c:cat><c:multiLvlStrRef><c:f>x</c:f><c:multiLvlStrCache>' + level((0, "Q1"), (1, ""))
                  + level((1, "2026"), (3, "2027")) + "</c:multiLvlStrCache></c:multiLvlStrRef></c:cat>")
        self.assertEqual(self.labels(f"<c:barChart>{chart_series('', sparse)}</c:barChart>"),
                         ["Category: Q1", "Category: 2026", "Category: 2027"])
        # A long outer label is never copied into the categories of its group.
        long = ('<c:cat><c:multiLvlStrRef><c:f>x</c:f><c:multiLvlStrCache>' + level(*((i, f"D{i}") for i in range(300)))
                + level((0, "Y" * 100_000)) + "</c:multiLvlStrCache></c:multiLvlStrRef></c:cat>")
        lines = self.labels(f"<c:barChart>{chart_series('', long)}</c:barChart>")
        self.assertEqual(lines[:2], ["Category: " + "Y" * 100_000 + " / D0", "Category: D1"])
        self.assertEqual((len(lines), lines[-1]), (201, "Category: … (100 more)"))

    def test_numeric_categories_and_data_values_produce_no_lines(self) -> None:
        numeric = ("<c:cat><c:numRef><c:f>Sheet1!$A$2</c:f><c:numCache><c:formatCode>General</c:formatCode>"
                   '<c:pt idx="0"><c:v>2025</c:v></c:pt></c:numCache></c:numRef></c:cat>')
        literal = '<c:cat><c:numLit><c:pt idx="0"><c:v>7</c:v></c:pt></c:numLit></c:cat>'
        plot = f"<c:barChart>{chart_series(chart_cached('Units'), numeric, '4242')}{chart_series('', literal)}</c:barChart>"
        self.assertEqual(self.labels(plot), ["Series: Units"])
        # Without any label at all, the chart keeps its placeholder.
        self.assertEqual(self.labels(f"<c:barChart>{chart_series('', numeric)}</c:barChart>"), [])

    def test_categories_are_capped_at_200_lines_per_chart(self) -> None:
        days = chart_categories(*(f"Day {n}" for n in range(1, 251)))
        lines = self.labels(f"<c:lineChart>{chart_series(chart_cached('Visits'), days)}</c:lineChart>")
        self.assertEqual(len(lines), 202)
        self.assertEqual(lines[:2], ["Series: Visits", "Category: Day 1"])
        self.assertEqual(lines[-2:], ["Category: Day 200", "Category: … (50 more)"])
        # Per-series categories share the cap; later series names still show.
        plot = (f"<c:barChart>{chart_series(chart_cached('A'), chart_categories(*(f'A{n}' for n in range(150))))}"
                f"{chart_series(chart_cached('B'), chart_categories(*(f'B{n}' for n in range(100))))}"
                f"{chart_series(chart_cached('C'), chart_categories('C0'))}</c:barChart>")
        lines = self.labels(plot)
        self.assertEqual(sum(line.startswith("Category: ") for line in lines), 201)
        self.assertEqual(lines[150:153], ["Category: A149", "Series: B", "Category: B0"])
        self.assertEqual(lines[-3:], ["Category: B49", "Category: … (51 more)", "Series: C"])
        # Exactly 200 categories need no such line.
        lines = self.labels(f"<c:lineChart>{chart_series('', chart_categories(*map(str, range(200))))}</c:lineChart>")
        self.assertEqual((len(lines), lines[-1]), (200, "Category: 199"))

    def test_without_labels_a_chart_keeps_its_placeholder(self) -> None:
        placeholder = "Figure:[Unsupported drawing]\n"
        body = anchored("Figure:", chart("chart"))
        unlabelled = object_parts()["word/charts/chart1.xml"]
        for name, data, relationships in (
            ("no labels", unlabelled, CHART_REL),
            ("no relationship", quarterly(), ""),
            ("no part", None, rel("chart", "chart", "charts/chart9.xml")),
            ("external", quarterly(), rel("chart", "chart", "https://example.invalid/chart.xml", external=True)),
            ("not a chart space", "<chart/>", CHART_REL),
            ("no chart", f'<c:chartSpace xmlns:c="{C}"/>', CHART_REL),
            ("no plot area", f'<c:chartSpace xmlns:c="{C}"><c:chart/></c:chartSpace>', CHART_REL),
        ):
            with self.subTest(name=name):
                prose, meta = self.extract(body, data, relationships=relationships)
                self.assertEqual(prose, placeholder)
                self.assertIn(UNSUPPORTED_DRAWING, meta["warnings"])
                self.assertNotIn(CHART_NOTE, meta["warnings"])
        # An Office 2016 chart (cx:chart) is not a c:chart and keeps today's output.
        cx = graphic("http://schemas.microsoft.com/office/drawing/2014/chartex",
                     '<cx:chart xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex" r:id="chart"/>')
        self.assertEqual(self.extract(anchored("Figure:", cx))[0], placeholder)

    def test_a_drawing_that_also_holds_a_picture_keeps_its_placeholder(self) -> None:
        shared = graphic(C, f'<c:chart xmlns:c="{C}" r:id="chart"/><pic:pic xmlns:pic="{PIC}"><pic:blipFill>'
                            '<a:blip r:embed="img"/></pic:blipFill></pic:pic>')
        prose, meta = self.extract(anchored("Figure:", shared), extra={"word/media/image1.png": "png"},
                                   relationships=CHART_REL + image_rel("img", "media/image1.png"))
        self.assertEqual(prose, f"Figure:[Unsupported drawing]\n\n{QUARTERLY_BLOCK}\n")
        self.assertIn(UNSUPPORTED_DRAWING, meta["warnings"])

    def test_charts_render_where_anchored_and_not_from_deletions_or_unselected_copies(self) -> None:
        sales = chart_space(f"<c:pieChart>{chart_series(chart_cached('Header sales'))}</c:pieChart>")
        header = f'<w:hdr xmlns:w="{W}" xmlns:r="{R}">{anchored("Head:", chart("hc"))}</w:hdr>'
        header_rels = f'<Relationships xmlns="{PKG_R}">{rel("hc", "chart", "charts/chart2.xml")}</Relationships>'
        # A chart in a text box, then a chart beside a SmartArt diagram in one paragraph.
        body = (anchored("Box:", modern_text_box(anchored("Inside:", chart("chart"))))
                + f'<w:p>{run("Both:")}<w:r>{smartart("dgmData")}</w:r><w:r>{chart("chart")}</w:r></w:p>'
                + '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>')
        prose, meta = self.extract(body, extra={"word/header1.xml": header, "word/_rels/header1.xml.rels": header_rels,
                                                "word/charts/chart2.xml": sales, **diagram_parts(PLAN)},
                                   relationships=CHART_REL + DIAGRAM_RELS + rel("headerRef", "header", "header1.xml"))
        self.assertEqual(prose, "[Header]\n\nHead:\n\n[Chart]\n\nSeries: Header sales\n\n[/Chart]\n\n[/Header]\n\n"
                                f"Box:\n\n[Text box]\n\nInside:\n\n{QUARTERLY_BLOCK}\n\n[/Text box]\n\n"
                                f"Both:\n\n{PLAN_BLOCK}\n\n{QUARTERLY_BLOCK}\n")
        self.assertEqual(meta["objects"], [chart_entry(quarterly()), part_entry("diagram", PLAN),
                                           chart_entry(quarterly()), chart_entry(sales, "header")])
        self.assertEqual([wn for wn in meta["warnings"] if "[Chart]" in wn or "[Diagram]" in wn], [CHART_NOTE, DIAGRAM_NOTE])
        # A chart in a tracked deletion is not in the accepted view.
        deleted = f'<w:p>{run("Kept.")}<w:del w:id="1" w:author="Ada"><w:r>{chart("chart")}</w:r></w:del></w:p>'
        prose, meta = self.extract(deleted)
        self.assertEqual(prose, "Kept.\n")
        self.assertNotIn("objects", meta)
        # Every compatibility copy's prose is read, but a chart renders only from the chosen one.
        block = (f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="c14">{anchored("Chosen:", chart("chart"))}'
                 f'</mc:Choice><mc:Fallback>{anchored("Other:", chart("chart"))}</mc:Fallback></mc:AlternateContent>')
        prose, meta = self.extract(block)
        self.assertEqual(prose, f"Chosen:\n\n{QUARTERLY_BLOCK}\n\nOther:[Unsupported drawing]\n")
        self.assertEqual(meta["objects"], [chart_entry(quarterly())])
        # Word's picture of the chart in mc:Fallback is not a part of the drawing of its own.
        inline = (f'<w:p>{run("Chart:")}<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="c14"><w:r>{chart("chart")}'
                  f'</w:r></mc:Choice><mc:Fallback><w:r>{vml_picture("fallback")}</w:r></mc:Fallback></mc:AlternateContent></w:p>')
        prose, meta = self.extract(inline, extra={"word/media/fallback.png": "fallback bytes"},
                                   relationships=CHART_REL + image_rel("fallback", "media/fallback.png"))
        self.assertEqual(prose, f"Chart:\n\n{QUARTERLY_BLOCK}\n")
        self.assertNotIn("Unsupported AlternateContent: content is not rendered in prose; inspect the DOCX in Word.",
                         meta["warnings"])
        # A chart in a comment is neither rendered nor recorded.
        comments = (f'<w:comments xmlns:w="{W}" xmlns:r="{R}"><w:comment w:id="1" w:author="Ada">'
                    f'{anchored("Note:", chart("chart"))}</w:comment></w:comments>')
        prose, meta = self.extract(f'<w:p>{start("1")}{run("Text.")}{end("1")}</w:p>', extra={"word/comments.xml": comments},
                                   relationships=CHART_REL + COMMENTS_REL)
        self.assertEqual(prose, "Text.\n")
        self.assertNotIn("objects", meta)

    def test_a_chart_part_referenced_twice_renders_twice(self) -> None:
        prose, meta = self.extract(anchored("One:", chart("chart")) + anchored("Two:", chart("chart")))
        self.assertEqual(prose, f"One:\n\n{QUARTERLY_BLOCK}\n\nTwo:\n\n{QUARTERLY_BLOCK}\n")
        self.assertEqual(meta["objects"], [chart_entry(quarterly())] * 2)

    def test_editing_a_label_changes_only_its_line(self) -> None:
        before = self.block(quarterly())
        for edit, line in (({"series_2026": "2026 (forecast)"}, ("Series: 2026", "Series: 2026 (forecast)")),
                           ({"category": "Q2 (est.)"}, ("Category: Q2", "Category: Q2 (est.)")),
                           ({"title": "Revenue by quarter"}, ("Title: Quarterly revenue", "Title: Revenue by quarter"))):
            with self.subTest(edit=edit):
                after = self.block(quarterly(**edit))
                changed = [(old, new) for old, new in zip(before.split("\n"), after.split("\n"), strict=True) if old != new]
                self.assertEqual(changed, [line])

    def fingerprint(self, data: str) -> str:
        """The objects sha256 of one anchored chart whose part holds ``data``."""
        _, meta = self.extract(anchored("Figure:", chart("chart")), data)
        (entry,) = meta["objects"]
        self.assertEqual(entry, chart_entry(data))
        return str(entry["sha256"])

    def test_renumbered_axis_ids_keep_the_chart_fingerprint(self) -> None:
        # LibreOffice writes new random axis IDs on every save, and changes nothing else.
        saved = self.fingerprint(crossed_chart(("77217256", "2760290")))
        self.assertEqual(self.fingerprint(crossed_chart(("90904435", "24668023"))), saved)
        self.assertEqual(self.fingerprint(crossed_chart(("1", "2"))), saved)
        # The IDs are numbered by first appearance, so swapping two values is a renumbering too.
        self.assertEqual(self.fingerprint(crossed_chart(("2760290", "77217256"))), saved)

    def test_other_chart_edits_still_change_the_fingerprint(self) -> None:
        saved = self.fingerprint(crossed_chart())
        serial = '<c:serAx><c:axId val="333"/><c:scaling/><c:delete val="0"/><c:crossAx val="111"/></c:serAx>'
        edits = {
            "a cached value": crossed_chart(value="99"),
            "a series name": crossed_chart(series="2026"),
            # Each axis crosses itself instead of the other one.
            "which axis crosses which": crossed_chart(crosses=("111", "222")),
            "an added axis": crossed_chart(extra_axis=serial),
            "an axis ID that is not a renumbering": crossed_chart(("111", "111")),
        }
        for name, data in edits.items():
            with self.subTest(edit=name):
                self.assertNotEqual(self.fingerprint(data), saved)

    def test_a_chart_part_too_large_to_parse_keeps_its_raw_hash(self) -> None:
        # Over the parsed-part cap the chart part cannot be parsed, so its fingerprint is the
        # streamed hash of its bytes, as before charts had a canonical form; no error is raised.
        from zipfile import ZipFile as Package

        from pilcrow import extract as module

        data = crossed_chart()
        make_docx(self.path, f'<w:p><w:r>{chart("chart")}</w:r></w:p>', extra=chart_parts(data),
                  relationships=CHART_REL)
        with Package(self.path) as package, patch.object(module, "MAX_PARSED_PART_BYTES", len(data) - 1):
            extractor = module.Reader(package)
            extractor.rels = extractor.relationships("word/document.xml")
            self.assertEqual(extractor.object_part("chart", "chart"), part_entry("chart", data))
        with Package(self.path) as package:
            extractor = module.Reader(package)
            extractor.rels = extractor.relationships("word/document.xml")
            self.assertEqual(extractor.object_part("chart", "chart"), chart_entry(data))

    def test_documents_without_labelled_charts_keep_their_companions(self) -> None:
        # Pinned from the companions Pilcrow wrote before charts had prose: OBJECT_BODY (an
        # unlabelled chart, a SmartArt diagram, an embedded object and an imported chunk).
        from pilcrow.extract import extract

        make_docx(self.path, OBJECT_BODY, extra=object_parts(), relationships=OBJECT_RELS)
        outputs = extract(self.path).outputs()
        self.assertEqual({name: hashlib.sha256(data).hexdigest() for name, data in outputs.items()}, {
            # Metadata re-pinned when charts got a canonical hash and recognised drawings stopped
            # warning about their wrapper markup (#77); the prose did not move.
            ".prose.md": "fec4a0a3752a5c8b11f07f875c2d26c283d7c5c06bd6f88d4277092e8d1f8ba9",
            ".meta.json": "743cec43e929caab6328a1f370ed3ce65b89d7072eb63188ca3bfa6538b4a27d",
        })


def anchored_graphic(uri: str, content: str) -> str:
    """A floating (wp:anchor) DrawingML graphic frame holding ``content``, with the position,
    extent, wrapping and properties Word writes around it."""
    return (f'<w:drawing><wp:anchor xmlns:wp="{WP}" distT="0" distB="0" distL="114300" distR="114300" simplePos="0" '
            'relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>'
            '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>'
            '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
            '<wp:extent cx="914400" cy="914400"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/>'
            f'<wp:docPr id="1" name="Graphic 1"/><wp:cNvGraphicFramePr/><a:graphic xmlns:a="{A}"><a:graphicData uri="{uri}">'
            f'{content}</a:graphicData></a:graphic></wp:anchor></w:drawing>')


def generic_warnings(meta: dict[str, Any]) -> list[str]:
    """The allowlist's generic construct warnings, without the specific notes."""
    return [wn for wn in meta["warnings"] if wn.startswith(("Unsupported Word construct", "Unsupported XML construct"))]


class RecognisedConstructTests(unittest.TestCase):
    """Constructs Pilcrow records and notes on its own do not also warn as unknown markup (#77)."""

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-recognised-")
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "essay.docx"

    def extract(self, body: str, *, extra: dict[str, str] | None = None, relationships: str = "") -> tuple[str, dict[str, Any]]:
        from pilcrow.extract import extract

        make_docx(self.path, body, extra=extra, relationships=relationships)
        result = extract(self.path)
        return result.prose, result.metadata

    def test_a_comment_annotation_mark_does_not_warn(self) -> None:
        # Word and LibreOffice start every comment with a w:annotationRef run.
        comments = comments_part({"1": "Please check."}).replace("<w:r>", "<w:r><w:annotationRef/></w:r><w:r>", 1)
        self.assertIn("annotationRef", comments)
        prose, meta = self.extract(f'<w:p>{start("1")}{run("Commented passage.")}{end("1")}</w:p>',
                                   extra={"word/comments.xml": comments}, relationships=COMMENTS_REL)
        self.assertEqual(prose, "Commented passage.\n")
        self.assertEqual(generic_warnings(meta), [])
        self.assertIn(COMMENT_NOTE, meta["warnings"])
        self.assertEqual([entry["text"] for entry in meta["review"] if entry["kind"] == "comment"], ["Please check."])

    def test_drawings_holding_pictures_charts_or_diagrams_give_only_their_own_notes(self) -> None:
        unlabelled = f'<c:chartSpace xmlns:c="{C}"><c:chart/></c:chartSpace>'
        graphics = {
            "picture": (PIC, f'<pic:pic xmlns:pic="{PIC}"><pic:nvPicPr><pic:cNvPr id="0" name="cat.png"/><pic:cNvPicPr/>'
                             '</pic:nvPicPr><pic:blipFill><a:blip r:embed="img"/><a:stretch><a:fillRect/></a:stretch>'
                             '</pic:blipFill><pic:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>',
                        [IMAGE_NOTE]),
            "chart": (C, f'<c:chart xmlns:c="{C}" r:id="chart"/>', [CHART_NOTE]),
            "unlabelled chart": (C, f'<c:chart xmlns:c="{C}" r:id="bare"/>', [UNSUPPORTED_DRAWING]),
            "diagram": (DGM, f'<dgm:relIds xmlns:dgm="{DGM}" r:dm="dgmData" r:lo="lo" r:qs="qs" r:cs="cs"/>', [DIAGRAM_NOTE]),
        }
        extra = {**chart_parts(quarterly()), **diagram_parts(PLAN), "word/media/image1.png": "png bytes",
                 "word/charts/chart2.xml": unlabelled}
        relationships = (CHART_REL + DIAGRAM_RELS + image_rel("img", "media/image1.png")
                         + rel("bare", "chart", "charts/chart2.xml"))
        for name, (uri, content, notes) in graphics.items():
            for wrap in (graphic, anchored_graphic):
                with self.subTest(graphic=name, wrapper=wrap.__name__):
                    _, meta = self.extract(anchored("Figure:", wrap(uri, content)), extra=extra, relationships=relationships)
                    self.assertEqual(generic_warnings(meta), [])
                    for note in notes:
                        self.assertIn(note, meta["warnings"])
                    if name == "picture":  # shown as a picture line (#132)
                        self.assertNotIn(UNSUPPORTED_DRAWING, meta["warnings"])
                    self.assertEqual(len(meta["images"]) + len(meta.get("objects", [])), 1)

    def test_a_compatibility_copy_holding_only_a_recognised_drawing_does_not_warn(self) -> None:
        # The recorded copy (the first mc:Choice) holds only a chart; the picture of it in
        # mc:Fallback is not read, as with text boxes.
        copies = (f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="c14">{chart("chart")}</mc:Choice>'
                  f'<mc:Fallback>{picture("img")}</mc:Fallback></mc:AlternateContent>')
        extra = {**chart_parts(quarterly()), "word/media/image1.png": "png bytes"}
        _, meta = self.extract(anchored("Figure:", copies), extra=extra,
                               relationships=CHART_REL + image_rel("img", "media/image1.png"))
        self.assertEqual(generic_warnings(meta), [])
        self.assertIn(CHART_NOTE, meta["warnings"])
        self.assertEqual(meta["objects"], [chart_entry(quarterly())])

    def test_drawings_holding_anything_else_still_warn(self) -> None:
        shape = (f'<wps:wsp xmlns:wps="{WPS}"><wps:cNvSpPr/><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
                 '</wps:spPr><wps:bodyPr/></wps:wsp>')
        group = (f'<wpg:wgp xmlns:wpg="{WPG}"><wpg:cNvGrpSpPr/><wpg:grpSpPr/><pic:pic xmlns:pic="{PIC}"><pic:blipFill>'
                 '<a:blip r:embed="img"/></pic:blipFill></pic:pic></wpg:wgp>')
        chartex = "http://schemas.microsoft.com/office/drawing/2014/chartex"
        # A drawing holding only a shape without a text box is a [Shape] line since #176
        # (test_images.ShapeLineTests); next to a chart it still warns.
        others = {
            "a grouped picture": (WPG, group, "wgp"),
            "a chartex chart": (chartex, f'<cx:chart xmlns:cx="{chartex}" r:id="chart"/>', "chart"),
            "a chart next to a shape": (C, f'<c:chart xmlns:c="{C}" r:id="chart"/>{shape}', "wsp"),
            "an empty frame": (PIC, "", "graphicData"),
        }
        extra = {**chart_parts(quarterly()), "word/media/image1.png": "png bytes"}
        relationships = CHART_REL + image_rel("img", "media/image1.png")
        for name, (uri, content, construct) in others.items():
            for wrap in (graphic, anchored_graphic):
                with self.subTest(graphic=name, wrapper=wrap.__name__):
                    _, meta = self.extract(anchored("Figure:", wrap(uri, content)), extra=extra, relationships=relationships)
                    warnings = generic_warnings(meta)
                    self.assertIn("Unsupported Word construct drawing; its semantics are not fully compared.", warnings)
                    self.assertIn(f"Unsupported XML construct {construct}; content may be omitted or approximate.", warnings)

    def test_documents_without_charts_comments_pictures_or_diagrams_keep_their_companions(self) -> None:
        # Pinned from the companions Pilcrow wrote before #77: headings, lists, a table, tracked
        # changes, a hyperlink, a symbol, text boxes (DrawingML and VML), an equation, an
        # embedded object, an imported chunk, WordArt and a footnote, in the body and a header.
        def outputs(sym: str) -> dict[str, str]:
            header = f'<w:hdr xmlns:w="{W}" xmlns:r="{R}">{anchored("Head:", vml_text_box(paragraph("In the header.")))}</w:hdr>'
            footnotes = (f'<w:footnotes xmlns:w="{W}"><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r>'
                         f'{run(" A note.")}</w:p></w:footnote></w:footnotes>')
            body = (paragraph("Title", '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>')
                    + paragraph("Dr. Smith wrote this. Art. 5 applies!")
                    + list_item("First item.", "1") + list_item("Nested.", "1", 1)
                    + "<w:tbl><w:tr><w:tc>" + paragraph("Cell text.") + "</w:tc><w:tc/></w:tr></w:tbl>"
                    + f'<w:p>{run("Kept ")}<w:ins w:id="5" w:author="Ada">{run("inserted")}</w:ins>'
                    + '<w:del w:id="6" w:author="Ada"><w:r><w:delText>gone</w:delText></w:r></w:del></w:p>'
                    + f'<w:p><w:hyperlink r:id="link">{run("A link")}</w:hyperlink>{sym}</w:p>'
                    + anchored("Box:", modern_text_box(paragraph("Inside the box.")))
                    + f'<w:p>{equation(energy())}</w:p><w:p><w:r>{vml_wordart("SALE")}</w:r></w:p>'
                    + f'<w:p>{run("Data: ")}<w:r>{ole_object("ole")}</w:r>{run("Noted.")}'
                    + '<w:r><w:footnoteReference w:id="1"/></w:r></w:p>' + alt_chunk("chunk")
                    + '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>')
            relationships = (NUMBERING_REL + rel("link", "hyperlink", "https://example.invalid/", external=True)
                             + rel("ole", "package", "embeddings/Microsoft_Excel_Worksheet.xlsx")
                             + rel("chunk", "aFChunk", "afchunk.htm") + rel("headerRef", "header", "header1.xml")
                             + rel("footnotes", "footnotes", "footnotes.xml"))
            extra = {"word/numbering.xml": numbering(abstract_num("0", level(0), level(1, "decimal", "%2.")), num("1", "0")),
                     "word/embeddings/Microsoft_Excel_Worksheet.xlsx": "workbook bytes", "word/afchunk.htm": "<p>Chunk</p>",
                     "word/header1.xml": header, "word/footnotes.xml": footnotes}
            make_docx(self.path, body, extra=extra, relationships=relationships)
            return extract_outputs(self.path)

        self.assertEqual(outputs(symbol()), {
            # Re-pinned when Symbol-font characters got prose (#88): the symbol reads α and its
            # note replaced the two sym warnings; nothing else moved. Re-pinned again when notes
            # moved after their reference without their ID (#92); metadata did not move.
            # Re-pinned when single-line table rows became one line (#111); metadata did not move.
            # Re-pinned when numbered list items read "1." (#113): only the nested decimal item moved.
            ".prose.md": "66e6bd234674ee08e6e156533af509fcce38fe05c4259aaa8acf0bc7d38308f3",
            ".meta.json": "0787d74eea5de9be0d93fd8caea271cda1540cc88a06c0e0bd16b21ff077c3fd",
        })
        # Without a w:sym, the metadata is what Pilcrow wrote before #88; the prose was re-pinned
        # when notes moved after their reference without their ID (#92).
        self.assertEqual(outputs(""), {
            # Re-pinned when single-line table rows became one line (#111); metadata did not move.
            # Re-pinned when numbered list items read "1." (#113): only the nested decimal item moved.
            ".prose.md": "a40a5077c8944e8a025789f00ded369150e90e7ffa71318f1f346e88ec82ed76",
            ".meta.json": "5881ea00c1e671c24207735d3e083613a0da08220feb3f4d85fb15496baa7ea3",
        })


def ruby(base: str, guide: str) -> str:
    """A w:ruby run as LibreOffice and Word write it: properties, then the guide, then the base."""
    return ('<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="12"/><w:hpsRaise w:val="22"/>'
            '<w:hpsBaseText w:val="24"/><w:lid w:val="ja-JP"/></w:rubyPr>'
            f'<w:rt>{run(guide) if guide else ""}</w:rt><w:rubyBase>{run(base)}</w:rubyBase></w:ruby></w:r>')


PTAB_MARK = '<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/>'
PTAB = f"<w:r>{PTAB_MARK}</w:r>"


class PositionalTabAndRubyTests(unittest.TestCase):
    """Positional tabs and ruby render as their text; row exceptions and bidi runs do not warn (#79)."""

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-ptab-ruby-")
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "essay.docx"

    def extract(self, body: str, *, extra: dict[str, str] | None = None, relationships: str = "") -> tuple[str, dict[str, Any]]:
        from pilcrow.extract import extract

        make_docx(self.path, body, extra=extra, relationships=relationships)
        result = extract(self.path)
        return result.prose, result.metadata

    def commented(self, content: str) -> dict[str, Any]:
        """The metadata of one paragraph holding ``content`` inside a tracked insertion inside comment 1."""
        body = (f'<w:p>{run("Read ")}{start("1")}<w:ins w:id="5" w:author="Ada">{content}</w:ins>{end("1")}'
                f'{run(" here.")}</w:p>')
        _, meta = self.extract(body, extra={"word/comments.xml": comments_part({"1": "Check."})},
                               relationships=COMMENTS_REL)
        return meta

    def test_a_positional_tab_renders_as_a_space(self) -> None:
        prose, meta = self.extract(f'<w:p>{run("Left")}{PTAB}{run("Right")}</w:p>')
        self.assertEqual(prose, "Left Right\n")
        self.assertEqual(generic_warnings(meta), [])

    def test_a_positional_tab_is_a_space_in_anchors_and_tracked_text(self) -> None:
        meta = self.commented(run("Left") + PTAB + run("Right"))
        self.assertEqual([e["anchor"] for e in meta["review"] if e["kind"] == "comment"], ["Left Right"])
        self.assertEqual([e["text"] for e in meta["review"] if e["kind"] == "ins"], ["Left Right"])
        self.assertEqual(generic_warnings(meta), [])

    def test_a_positional_tab_in_an_equation_is_a_space(self) -> None:
        prose, _ = self.extract(f'<w:p>{equation(math_run("a") + f"<m:r>{PTAB_MARK}</m:r>" + math_run("b"))}</w:p>')
        self.assertIn("[Math: a b]", prose)

    def test_ruby_renders_its_base_then_the_guide_in_parentheses(self) -> None:
        prose, meta = self.extract(f'<w:p>{run("Read ")}{ruby("漢字", "かんじ")}{run(" here.")}</w:p>')
        self.assertEqual(prose, "Read 漢字(かんじ) here.\n")
        self.assertEqual(generic_warnings(meta), [])

    def test_ruby_with_an_empty_guide_renders_its_base(self) -> None:
        prose, meta = self.extract(f'<w:p>{run("Read ")}{ruby("漢字", "")}{run(" here.")}</w:p>')
        self.assertEqual(prose, "Read 漢字 here.\n")
        self.assertEqual(generic_warnings(meta), [])
        # A guide of only a space or a line break shows nothing either.
        for guide in (run(" "), "<w:r><w:br/></w:r>"):
            with self.subTest(guide=guide):
                body = f'<w:p><w:r><w:ruby><w:rt>{guide}</w:rt><w:rubyBase>{run("B")}</w:rubyBase></w:ruby></w:r>{run("x")}</w:p>'
                self.assertEqual(self.extract(body)[0], "Bx\n")

    def test_ruby_and_positional_tabs_in_deletions_and_comment_text(self) -> None:
        body = (f'<w:p>{run("Kept.")}{start("1")}<w:del w:id="5" w:author="Ada"><w:r><w:ruby><w:rt><w:r><w:delText>g</w:delText>'
                '</w:r></w:rt><w:rubyBase><w:r><w:delText>B</w:delText></w:r></w:rubyBase></w:ruby></w:r></w:del>'
                f'{end("1")}</w:p>')
        comment = comments_part({"1": "a"}).replace("</w:t></w:r>", f"</w:t></w:r>{PTAB}{ruby('B', 'g')}", 1)
        prose, meta = self.extract(body, extra={"word/comments.xml": comment}, relationships=COMMENTS_REL)
        self.assertEqual(prose, "Kept.\n")
        self.assertEqual([(e["kind"], e["text"]) for e in meta["review"]], [("del", "B(g)"), ("comment", "a B(g)")])
        self.assertEqual([e["anchor"] for e in meta["review"] if e["kind"] == "comment"], [""])
        self.assertEqual(generic_warnings(meta), [])

    def test_ruby_renders_the_same_in_anchors_and_tracked_text(self) -> None:
        meta = self.commented(ruby("漢字", "かんじ"))
        self.assertEqual([e["anchor"] for e in meta["review"] if e["kind"] == "comment"], ["漢字(かんじ)"])
        self.assertEqual([e["text"] for e in meta["review"] if e["kind"] == "ins"], ["漢字(かんじ)"])
        meta = self.commented(ruby("漢字", ""))
        self.assertEqual([e["anchor"] for e in meta["review"] if e["kind"] == "comment"], ["漢字"])
        self.assertEqual([e["text"] for e in meta["review"] if e["kind"] == "ins"], ["漢字"])

    def test_a_comment_marker_inside_ruby_counts_as_at_its_edge(self) -> None:
        def anchors(guide: str, base: str, after: str = "", before: str = "") -> tuple[list[str], list[str]]:
            body = (f'<w:p>{before}{run("Before ")}<w:r><w:ruby><w:rt>{guide}</w:rt><w:rubyBase>{base}</w:rubyBase>'
                    f'</w:ruby></w:r>{after}</w:p>')
            _, meta = self.extract(body, extra={"word/comments.xml": comments_part({"1": "Check."})},
                                   relationships=COMMENTS_REL)
            return ([e["anchor"] for e in meta["review"] if e["kind"] == "comment"],
                    [wn for wn in meta["warnings"] if wn == UNCLOSED_COMMENT_NOTE])

        # Started in the guide and ended in the base, as stored: the whole ruby, no unclosed range.
        across = (f'{start("1")}{run("かんじ")}', f'{run("漢字")}{end("1")}')
        self.assertEqual(anchors(*across), (["漢字(かんじ)"], []))
        self.assertEqual(anchors(f'{start("1")}{run("かんし")}', across[1]), (["漢字(かんし)"], []))
        after = f'{run(" here.")}{end("1")}'
        for guide, base in ((run("かんじ"), f'{start("1")}{run("漢字")}'), (f'{start("1")}{run("かんじ")}', run("漢字")),
                            (f'{run("かん")}{start("1")}{run("じ")}', run("漢字")), (run("かんじ"), f'{run("漢字")}{start("1")}')):
            with self.subTest(guide=guide, base=base):  # started inside, ended after
                self.assertEqual(anchors(guide, base, after), (["漢字(かんじ) here."], []))
        # Started before and ended inside the base, or right after the ruby: the same text.
        for base in (f'{run("漢字")}{end("1")}', f'{run("漢")}{end("1")}{run("字")}'):
            with self.subTest(base=base):
                self.assertEqual(anchors(run("かんじ"), base, before=start("1")), (["Before 漢字(かんじ)"], []))
        self.assertEqual(anchors(run("かんじ"), run("漢字"), end("1"), before=start("1")), (["Before 漢字(かんじ)"], []))
        # An end without a start inside the ruby runs from the part's start through the whole ruby.
        self.assertEqual(anchors(run("かんじ"), f'{run("漢")}{end("1")}{run("字")}'),
                         (["Before 漢字(かんじ)"], [UNCLOSED_COMMENT_NOTE]))

    def test_ruby_in_an_unselected_copy_adds_nothing_to_anchors(self) -> None:
        copies = (f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="wps">{paragraph("B")}</mc:Choice>'
                  f'<mc:Fallback><w:p>{ruby("漢字", "かんじ")}</w:p></mc:Fallback></mc:AlternateContent>')
        body = f'<w:p>{start("1")}{run("A")}</w:p>{copies}<w:p>{end("1")}</w:p>'
        _, meta = self.extract(body, extra={"word/comments.xml": comments_part({"1": "Check."})},
                               relationships=COMMENTS_REL)
        self.assertEqual([e["anchor"] for e in meta["review"] if e["kind"] == "comment"], ["A B"])

    def test_a_tracked_deletion_inside_a_ruby_guide_is_left_out(self) -> None:
        guide = (f'<w:rt>{run("かん")}<w:del w:id="7" w:author="Ada"><w:r><w:delText>ぢ</w:delText></w:r></w:del>'
                 f'<w:ins w:id="8" w:author="Ada">{run("じ")}</w:ins></w:rt>')
        body = f'<w:p><w:r><w:ruby>{guide}<w:rubyBase>{run("漢字")}</w:rubyBase></w:ruby></w:r></w:p>'
        prose, meta = self.extract(body)
        self.assertEqual(prose, "漢字(かんじ)\n")
        self.assertEqual([(e["kind"], e["text"]) for e in meta["review"]], [("del", "ぢ"), ("ins", "じ")])

    def test_row_property_exceptions_do_not_warn(self) -> None:
        exceptions = ('<w:tblPrEx><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
                      '</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="10" w:type="dxa"/>'
                      '</w:tblCellMar></w:tblPrEx>')
        body = f'<w:tbl><w:tr>{exceptions}<w:tc>{paragraph("Cell text.")}</w:tc></w:tr></w:tbl>'
        prose, meta = self.extract(body)
        self.assertEqual(prose, "[Table]\n\n| Cell text. |\n\n[/Table]\n")
        self.assertEqual(generic_warnings(meta), [])

    def test_hidden_text_and_tracked_formatting_inside_exceptions_and_ruby_properties_still_note(self) -> None:
        hidden = "Hidden text is included; visibility formatting is not applied."
        tracked = "Tracked formatting or structure changes are not fully represented; inspect the DOCX."
        change = ('<w:tblPrEx><w:tblLayout w:type="fixed"/><w:tblPrExChange w:id="3" w:author="Ada">'
                  '<w:tblPrEx/></w:tblPrExChange></w:tblPrEx>')
        _, meta = self.extract(f'<w:tbl><w:tr>{change}<w:tc>{paragraph("Cell.")}</w:tc></w:tr></w:tbl>')
        self.assertIn(tracked, meta["warnings"])
        self.assertEqual(generic_warnings(meta), [])
        # w:rubyPr holds no run properties in the schema; a stray w:vanish there still notes.
        vanished = ruby("漢字", "かんじ").replace("<w:rubyPr>", "<w:rubyPr><w:vanish/>")
        _, meta = self.extract(f"<w:p>{vanished}</w:p>")
        self.assertIn(hidden, meta["warnings"])
        self.assertEqual(generic_warnings(meta), [])

    def test_bidirectional_embedding_and_override_do_not_warn(self) -> None:
        body = (f'<w:p><w:dir w:val="rtl">{run("שלום")}</w:dir>{run(" and ")}'
                f'<w:bdo w:val="ltr">{run("abc")}</w:bdo></w:p>')
        prose, meta = self.extract(body)
        self.assertEqual(prose, "שלום and abc\n")
        self.assertEqual(generic_warnings(meta), [])

    def test_documents_without_these_constructs_keep_their_companions(self) -> None:
        # Pinned from the companions Pilcrow wrote before #79: tabs, line breaks, a tracked insertion
        # and deletion, a comment over tabbed text, a table with table, row and cell properties,
        # a header and a footnote.
        header = f'<w:hdr xmlns:w="{W}">{paragraph("Head")}</w:hdr>'
        footnotes = (f'<w:footnotes xmlns:w="{W}"><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r>'
                     f'{run(" A note.")}</w:p></w:footnote></w:footnotes>')
        body = (paragraph("Title", '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>')
                + f'<w:p>{run("Left")}<w:r><w:tab/></w:r>{run("Right")}<w:r><w:br/></w:r>{run("Next.")}</w:p>'
                + f'<w:p>{start("1")}{run("Kept ")}<w:ins w:id="5" w:author="Ada">{run("in")}<w:r><w:tab/></w:r>'
                + f'{run("serted")}</w:ins>{end("1")}'
                + '<w:del w:id="6" w:author="Ada"><w:r><w:delText>gone</w:delText></w:r></w:del>'
                + '<w:r><w:footnoteReference w:id="1"/></w:r></w:p>'
                + '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid>'
                + '<w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:w="100" w:type="dxa"/></w:tcPr>'
                + paragraph("Cell text.") + "</w:tc></w:tr></w:tbl>"
                + '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>')
        relationships = (COMMENTS_REL + rel("headerRef", "header", "header1.xml")
                         + rel("footnotes", "footnotes", "footnotes.xml"))
        extra = {"word/comments.xml": comments_part({"1": "Check."}), "word/header1.xml": header,
                 "word/footnotes.xml": footnotes}
        from pilcrow.extract import extract

        make_docx(self.path, body, extra=extra, relationships=relationships)
        outputs = extract(self.path).outputs()
        self.assertEqual({name: hashlib.sha256(data).hexdigest() for name, data in outputs.items()}, {
            # Re-pinned when notes moved after their reference without their ID (#92); metadata did not move.
            # Re-pinned when single-line table rows became one line (#111); metadata did not move.
            ".prose.md": "ec662d65fbdb3b16c8cdc1bd70caa0e65aeb76c6fc937c5914c28efdd9cb6821",
            ".meta.json": "76795be19c8062de342e13c4dd9af297986fdaae607cc48d1657002c021fd114",
        })


class NestedFieldTests(unittest.TestCase):
    """Fields nested in another field's code show nothing; Word shows only the outer result (#86)."""

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-nested-fields-")
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "essay.docx"

    def extract(self, body: str, *, extra: dict[str, str] | None = None, relationships: str = "") -> tuple[str, dict[str, Any]]:
        from pilcrow.extract import extract

        make_docx(self.path, body, extra=extra, relationships=relationships)
        result = extract(self.path)
        return result.prose, result.metadata

    def test_two_levels_deep_shows_only_the_outer_result(self) -> None:
        # { IF { = { PAGE } + 1 } > 2 "a" "b" }
        sum_field = complex_field(code(" = ") + complex_field(code(" PAGE "), run("1")) + code(" + 1 "), run("2"))
        outer = complex_field(code(" IF ") + sum_field + code(' > 2 "a" "b" '), run("b"))
        prose, meta = self.extract(f'<w:p>{run("Pick ")}{outer}</w:p>')
        self.assertEqual(prose, "Pick b\n")
        self.assertEqual(meta["fields"], [field_entry("PAGE"), field_entry("= + 1"), field_entry('IF > 2 "a" "b"')])

    def test_a_field_in_another_fields_result_still_renders(self) -> None:
        # A TOC entry's PAGEREF sits in the TOC's result, which Word shows.
        entry = run("Introduction ") + complex_field(code(r" PAGEREF _Toc1 \h "), run("3"))
        toc = complex_field(code(r' TOC \o "1-3" '), entry)
        prose, meta = self.extract(f"<w:p>{toc}</w:p>")
        self.assertEqual(prose, "Introduction [PAGEREF]\n")
        self.assertEqual([field["command"] for field in meta["fields"]], ["PAGEREF", "TOC"])

    def test_everything_inside_a_nested_field_is_hidden(self) -> None:
        # Breaks, tabs, symbols, form-state glyphs, simple fields and further nested fields.
        inner = complex_field(code(" QUOTE "), run("x") + "<w:r><w:br/><w:tab/></w:r>" + symbol()
                              + checkbox("1") + '<w:fldSimple w:instr=" PAGE "><w:r><w:t>7</w:t></w:r></w:fldSimple>'
                              + complex_field(code(" NUMPAGES "), run("9")))
        prose, meta = self.extract(f'<w:p>{run("Shown")}{complex_field(code(" IF ") + inner, run("!"))}</w:p>')
        self.assertEqual(prose, "Shown!\n")
        self.assertEqual([field["command"] for field in meta["fields"]],
                         ["FORMCHECKBOX", "PAGE", "NUMPAGES", "QUOTE", "IF"])
        # The symbol is still recorded, though not shown.
        self.assertEqual(len(meta["objects"]), 1)

    def test_a_text_box_in_a_nested_field_is_hidden_but_keeps_its_metadata(self) -> None:
        boxed = f'<w:p>{run("Boxed ")}{complex_field(code(" PAGE "), run("7"))}</w:p>'
        inner = complex_field(code(" QUOTE "), run("x") + f"<w:r>{modern_text_box(boxed)}</w:r>")
        prose, meta = self.extract(f'<w:p>{run("Shown")}{complex_field(code(" IF ") + inner, run("!"))}</w:p>')
        self.assertEqual(prose, "Shown!\n")
        self.assertIn("Unsupported drawing: content is not rendered in prose; inspect the DOCX in Word.", meta["warnings"])
        # The box's own field is still recorded, so changing it makes companions stale.
        self.assertEqual([field["command"] for field in meta["fields"]], ["PAGE", "QUOTE", "IF"])

    def test_a_text_box_is_its_own_story_for_open_field_codes(self) -> None:
        # The box renders after its anchoring paragraph, while a field code that begins after
        # the box and continues into the next paragraph is still open; the box's own field
        # is not nested in that code.
        boxed = f'<w:p>{run("Box page ")}{complex_field(code(" PAGE "), run("7"))}</w:p>'
        body = (f'<w:p>{run("Anchor ")}<w:r>{modern_text_box(boxed)}</w:r>{field_char("begin")}{code(" IF ")}</w:p>'
                + "<w:p>" + code(' "a" "b" ') + f'{field_char("separate")}{run("b")}{field_char("end")}</w:p>')
        prose, meta = self.extract(body)
        self.assertIn("Box page [PAGE]", prose)
        self.assertEqual([field["command"] for field in meta["fields"]], ["PAGE", "IF"])

    def test_an_unclosed_field_in_a_text_box_ends_with_the_box(self) -> None:
        # A box's unclosed field is closed at the box's edge, so it hides nothing after it in
        # the body, whether the box is shown or inside a hidden nested field.
        unclosed = f'<w:p>{field_char("begin")}{code(" IF ")}{complex_field(code(" PAGE "), run("1"))}</w:p>'
        page = complex_field(code(" PAGE "), run("5"))
        hidden_box = complex_field(code(" QUOTE "), f"<w:r>{modern_text_box(unclosed)}</w:r>")
        body = (f'<w:p>{run("Anchor")}<w:r>{modern_text_box(unclosed)}</w:r></w:p>'
                f'<w:p>{run("Body page ")}{page}</w:p>'
                f'<w:p>{complex_field(code(" IF ") + hidden_box, run("shown"))}</w:p>'
                f'<w:p>{run("Later page ")}{page}</w:p>')
        prose, meta = self.extract(body)
        self.assertIn("Body page [PAGE]\n\nshown\n\nLater page [PAGE]\n", prose)
        self.assertIn("Unclosed field codes found; saved display text may be incomplete.", meta["warnings"])
        self.assertEqual([field["command"] for field in meta["fields"]],
                         ["PAGE", "IF", "PAGE", "PAGE", "IF", "QUOTE", "IF", "PAGE"])

    def test_a_simple_field_in_a_field_code_is_hidden(self) -> None:
        inner = '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>'
        outer = complex_field(code(" IF ") + inner + code(' > 2 "a" "b" '), run("b"))
        prose, meta = self.extract(f"<w:p>{outer}</w:p>")
        self.assertEqual(prose, "b\n")
        self.assertEqual([field["command"] for field in meta["fields"]], ["PAGE", "IF"])

    def test_stray_text_in_a_top_level_field_code_still_renders(self) -> None:
        # Malformed: a text run in a field's code part. It renders as before.
        prose, _ = self.extract(f'<w:p>{complex_field(code(" PAGE ") + run("stray "), run("3"))}</w:p>')
        self.assertEqual(prose, "stray [PAGE]\n")

    def test_an_unclosed_field_hides_only_its_nested_code_fields(self) -> None:
        unclosed = field_char("begin") + code(" IF ") + complex_field(code(" PAGE "), run("1")) + field_char("separate")
        prose, meta = self.extract(f'<w:p>{unclosed}{run("Result")}</w:p>{paragraph("After.")}')
        self.assertEqual(prose, "Result\n\nAfter.\n")
        self.assertIn("Unclosed field codes found; saved display text may be incomplete.", meta["warnings"])
        self.assertEqual([field["command"] for field in meta["fields"]], ["PAGE", "IF"])
        # A field missing its separate and end keeps its code open to the end of its part, so a
        # field after it is nested in that code; text outside a nested field still renders.
        page = complex_field(code(" PAGE "), run("5"))
        prose, meta = self.extract(f'<w:p>{field_char("begin")}{code(" IF ")}</w:p><w:p>{run("Later ")}{page}</w:p>'
                                   + paragraph("Next."))
        self.assertEqual(prose, "Later\n\nNext.\n")
        self.assertIn("Unclosed field codes found; saved display text may be incomplete.", meta["warnings"])
        self.assertEqual([field["command"] for field in meta["fields"]], ["PAGE", "IF"])

    def test_header_footer_and_table_cell(self) -> None:
        extra = {"word/header1.xml": f'<w:hdr xmlns:w="{W}"><w:p>{continued()}</w:p></w:hdr>',
                 "word/footer1.xml": f'<w:ftr xmlns:w="{W}"><w:p>{run("Page ")}{continued()}</w:p></w:ftr>'}
        relationships = rel("headerRef", "header", "header1.xml") + rel("footerRef", "footer", "footer1.xml")
        body = ('<w:tbl><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc>'
                f'<w:p>{run("Cell ")}{continued()}</w:p></w:tc></w:tr></w:tbl>'
                '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/>'
                '<w:footerReference w:type="default" r:id="footerRef"/></w:sectPr>')
        prose, meta = self.extract(body, extra=extra, relationships=relationships)
        self.assertEqual(prose, "[Header]\n\nContinued on next page\n\n[/Header]\n\n"
                                "[Table]\n\n| Cell Continued on next page |\n\n[/Table]\n\n"
                                "[Footer]\n\nPage Continued on next page\n\n[/Footer]\n")
        self.assertEqual(len(meta["fields"]), 9)

    def test_a_comment_anchor_and_hyperlink_leave_out_the_hidden_text(self) -> None:
        body = (f'<w:p>{start("1")}{run("Terms apply. ")}{continued()}{end("1")}</w:p>'
                f'<w:p><w:hyperlink w:anchor="terms">{run("See ")}{continued()}</w:hyperlink></w:p>')
        prose, meta = self.extract(body, extra={"word/comments.xml": comments_part({"1": "Check."})},
                                   relationships=COMMENTS_REL)
        (comment,) = [entry for entry in meta["review"] if entry["kind"] == "comment"]
        self.assertEqual(comment["anchor"], "Terms apply. Continued on next page")
        self.assertEqual(meta["hyperlinks"], [{"text": "See Continued on next page", "target": "#terms",
                                               "part": "word/document.xml"}])
        self.assertEqual(prose, "Terms apply.\nContinued on next page\n\nSee Continued on next page\n")

    def test_documents_without_nested_code_fields_keep_their_companions(self) -> None:
        # Pins the companions, from before nested code fields were hidden (re-pinned when the
        # PAGE, PAGEREF, DATE and NUMPAGES results became tokens, #96, and when form field names
        # were left out, #184), of fields that are not nested in a code: a PAGE field, a TOC with
        # a PAGEREF in its result, stray code text, a simple field, a form checkbox, and an
        # unclosed field, in the body and a footer.
        footer = f'<w:ftr xmlns:w="{W}"><w:p>{run("Page ")}{complex_field(code(" PAGE "), run("2"))}</w:p></w:ftr>'
        toc = complex_field(code(r' TOC \o "1-3" '),
                            run("Introduction ") + complex_field(code(r" PAGEREF _Toc1 \h "), run("3")))
        body = (f'<w:p>{run("Page ")}{complex_field(code(" PAGE "), run("3"))}</w:p><w:p>{toc}</w:p>'
                f'<w:p>{complex_field(code(" DATE ") + run("stray "), run("today"))}</w:p>'
                '<w:p><w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>4</w:t></w:r></w:fldSimple></w:p>'
                f'<w:p>{run("Agree: ")}{checkbox("1")}</w:p>'
                f'<w:p>{field_char("begin")}{code(" REF x ")}{field_char("separate")}{run("open")}</w:p>'
                '<w:sectPr><w:footerReference w:type="default" r:id="footerRef"/></w:sectPr>')
        from pilcrow.extract import extract

        make_docx(self.path, body, extra={"word/footer1.xml": footer},
                  relationships=rel("footerRef", "footer", "footer1.xml"))
        outputs = extract(self.path).outputs()
        self.assertEqual({name: hashlib.sha256(data).hexdigest() for name, data in outputs.items()}, {
            ".prose.md": "9913bd52dfa03b24e47d7288d54dd91d29c1b763a915d72931c73855de733adc",
            ".meta.json": "983d0ce779134f15bc2b18003baff520749940d9e235d727a667b401c766ec2d",
        })


TRACKED_FORMATTING = "Tracked formatting or structure changes are not fully represented; inspect the DOCX."


def mark(kind: str = "del") -> str:
    """A paragraph mark's run properties recording a tracked ``kind`` change to the mark."""
    return f'<w:rPr><w:{kind} w:id="90" w:author="Ada" w:date="2026-01-01T00:00:00Z"/></w:rPr>'


def marked(text: str, kind: str = "del", properties: str = "") -> str:
    """A paragraph whose mark is a tracked change: del and moveFrom join it to the next paragraph,
    ins and moveTo start it as a new paragraph."""
    return paragraph(text, f"<w:pPr>{properties}{mark(kind)}</w:pPr>")


class TrackedParagraphMarkTests(unittest.TestCase):
    """Tracked changes to paragraph marks are applied in prose, as in Word's accepted view (#90)."""

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-paragraph-marks-")
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "essay.docx"

    def extract(self, body: str, *, extra: dict[str, str] | None = None, relationships: str = "") -> tuple[str, dict[str, Any]]:
        from pilcrow.extract import extract

        make_docx(self.path, body, extra=extra, relationships=relationships)
        result = extract(self.path)
        return result.prose, result.metadata

    def test_a_deleted_mark_joins_the_next_paragraph_with_no_space(self) -> None:
        for kind in ("del", "moveFrom"):
            with self.subTest(kind=kind):
                prose, meta = self.extract(marked("The first half ends here", kind)
                                           + paragraph("and the second half follows."))
                self.assertEqual(prose, "The first half ends hereand the second half follows.\n")
                self.assertNotIn(TRACKED_FORMATTING, meta["warnings"])
                # Paragraph-mark changes add no review entries.
                self.assertFalse(meta.get("review"), meta)

    def test_a_chain_of_deleted_marks_is_one_paragraph(self) -> None:
        body = marked("One, ") + marked("two, ", "moveFrom") + paragraph("three.") + paragraph("Four.")
        prose, meta = self.extract(body)
        self.assertEqual(prose, "One, two, three.\n\nFour.\n")
        self.assertNotIn(TRACKED_FORMATTING, meta["warnings"])

    def test_markers_between_the_paragraphs_do_not_stop_the_join(self) -> None:
        body = marked("Joined ") + '<w:bookmarkStart w:id="0" w:name="here"/><w:proofErr w:type="spellStart"/>' \
            + paragraph("text.")
        self.assertEqual(self.extract(body)[0], "Joined text.\n")

    def test_a_deleted_heading_reads_as_the_body_paragraph_it_joins(self) -> None:
        heading = ('<w:p><w:pPr><w:pStyle w:val="Heading1"/>' + mark() + '</w:pPr>'
                   '<w:del w:id="91" w:author="Ada"><w:r><w:delText>Old heading</w:delText></w:r></w:del></w:p>')
        prose, meta = self.extract(heading + paragraph("Body text."))
        self.assertEqual(prose, "Body text.\n")
        self.assertNotIn(TRACKED_FORMATTING, meta["warnings"])
        # The joined paragraph takes the last paragraph's rendering, heading or not.
        prose, _ = self.extract(marked("Lead ") + paragraph("in.", '<w:pPr><w:pStyle w:val="Heading2"/></w:pPr>'))
        self.assertEqual(prose, "## Lead in.\n")

    def test_a_joined_list_item_takes_the_last_paragraphs_list_rendering(self) -> None:
        extra = {"word/numbering.xml": numbering(abstract_num("0", level(0)), num("1", "0"))}
        numbered = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
        prose, meta = self.extract(marked("Item ", properties=numbered) + paragraph("then text."),
                                   extra=extra, relationships=NUMBERING_REL)
        self.assertEqual(prose, "Item then text.\n")
        self.assertEqual(meta["lists"], [])
        prose, meta = self.extract(marked("Text ") + list_item("then item.", "1"), extra=extra, relationships=NUMBERING_REL)
        self.assertEqual(prose, "- Text then item.\n")
        self.assertIn(LIST_NOTE, meta["warnings"])

    def test_a_comment_anchor_has_no_space_at_a_joined_boundary(self) -> None:
        def anchor(first: str) -> str:
            body = first.replace("<w:r>", start("1") + "<w:r>", 1) + f'<w:p>{run("second")}{end("1")}</w:p>'
            _, meta = self.extract(body, extra={"word/comments.xml": comments_part({"1": "Check."})},
                                   relationships=COMMENTS_REL)
            (comment,) = [entry for entry in meta["review"] if entry["kind"] == "comment"]
            return str(comment["anchor"])

        self.assertEqual(anchor(marked("first")), "firstsecond")
        self.assertEqual(anchor(paragraph("first")), "first second")

    def test_a_comment_range_starting_between_joined_paragraphs(self) -> None:
        body = marked("first ") + start("1") + f'<w:p>{run("second")}{end("1")}</w:p>'
        prose, meta = self.extract(body, extra={"word/comments.xml": comments_part({"1": "Check."})},
                                   relationships=COMMENTS_REL)
        self.assertEqual(prose, "first second\n")
        (comment,) = [entry for entry in meta["review"] if entry["kind"] == "comment"]
        self.assertEqual(comment["anchor"], "second")

    def test_a_text_box_in_a_joined_paragraph_follows_the_joined_paragraph(self) -> None:
        first = (f'<w:p><w:pPr>{mark()}</w:pPr>{run("Anchor ")}'
                 f'<w:r>{modern_text_box(paragraph("Inside the box."))}</w:r></w:p>')
        prose, meta = self.extract(first + paragraph("and tail.") + paragraph("Next."))
        self.assertEqual(prose, "Anchor and tail.\n\n[Text box]\n\nInside the box.\n\n[/Text box]\n\nNext.\n")
        self.assertNotIn(TRACKED_FORMATTING, meta["warnings"])

    def test_paragraphs_join_inside_a_cell_and_a_text_box(self) -> None:
        cell = f'<w:tbl><w:tr><w:tc>{marked("Cell ")}{paragraph("text.")}</w:tc></w:tr></w:tbl>'
        prose, meta = self.extract(cell)
        self.assertEqual(prose, "[Table]\n\n| Cell text. |\n\n[/Table]\n")
        self.assertNotIn(TRACKED_FORMATTING, meta["warnings"])
        prose, meta = self.extract(anchored("Box:", modern_text_box(marked("Boxed ") + paragraph("text."))))
        self.assertEqual(prose, "Box:\n\n[Text box]\n\nBoxed text.\n\n[/Text box]\n")
        self.assertNotIn(TRACKED_FORMATTING, meta["warnings"])

    def test_a_deleted_mark_is_never_joined_across_a_container(self) -> None:
        sdt = f"<w:sdt><w:sdtPr/><w:sdtContent>{paragraph('Controlled.')}</w:sdtContent></w:sdt>"
        inserted = f'<w:ins w:id="92" w:author="Ada">{paragraph("Inserted.")}</w:ins>'
        cases = {
            "end of a cell": (f'<w:tbl><w:tr><w:tc>{marked("Cell.")}</w:tc><w:tc>{paragraph("Next cell.")}</w:tc>'
                              "</w:tr></w:tbl>",
                              "[Table]\n\n| Cell. | Next cell. |\n\n[/Table]\n"),
            "before a table": (marked("Before.") + f'<w:tbl><w:tr><w:tc>{paragraph("Cell.")}</w:tc></w:tr></w:tbl>',
                               "Before.\n\n[Table]\n\n| Cell. |\n\n[/Table]\n"),
            "end of the story": (paragraph("First.") + marked("Last.") + "<w:sectPr/>", "First.\n\nLast.\n"),
            "before a content control": (marked("Before.") + sdt, "Before.\n\nControlled.\n"),
            "before a block-level insertion": (marked("Before.") + inserted, "Before.\n\nInserted.\n"),
            "before an equation": (marked("Before.") + equation("x"), "Before.\n\n[Math: x]\n"),
        }
        for case, (body, expected) in cases.items():
            for kind in ("del", "moveFrom"):
                with self.subTest(case=case, kind=kind):
                    prose, meta = self.extract(body.replace(mark(), mark(kind)))
                    self.assertEqual(prose, expected)
                    self.assertIn(TRACKED_FORMATTING, meta["warnings"])

    def test_inserted_marks_do_not_warn_but_formatting_changes_do(self) -> None:
        for kind in ("ins", "moveTo"):
            with self.subTest(kind=kind):
                prose, meta = self.extract(paragraph("Old paragraph.") + marked("New paragraph.", kind)
                                           + paragraph("Last."))
                self.assertEqual(prose, "Old paragraph.\n\nNew paragraph.\n\nLast.\n")
                self.assertNotIn(TRACKED_FORMATTING, meta["warnings"])
                self.assertFalse(meta.get("review"), meta)
        changes = {
            "rPrChange": paragraph("Text.", '<w:pPr><w:rPr><w:b/><w:rPrChange w:id="93" w:author="Ada"><w:rPr/>'
                                            "</w:rPrChange></w:rPr></w:pPr>"),
            "pPrChange": paragraph("Text.", '<w:pPr><w:jc w:val="center"/><w:pPrChange w:id="94" w:author="Ada">'
                                            '<w:pPr/></w:pPrChange></w:pPr>'),
            "inserted mark with rPrChange": paragraph("Text.", '<w:pPr><w:rPr><w:ins w:id="95" w:author="Ada"/><w:b/>'
                                                               '<w:rPrChange w:id="96" w:author="Ada"><w:rPr/>'
                                                               "</w:rPrChange></w:rPr></w:pPr>"),
        }
        for case, body in changes.items():
            with self.subTest(case=case):
                self.assertIn(TRACKED_FORMATTING, self.extract(body + paragraph("Next."))[1]["warnings"])

    def test_an_inserted_and_deleted_mark_joins(self) -> None:
        both = paragraph("Split ", '<w:pPr><w:rPr><w:ins w:id="97" w:author="Ada"/>'
                                   '<w:del w:id="98" w:author="Bo"/></w:rPr></w:pPr>')
        prose, meta = self.extract(both + paragraph("and rejoined."))
        self.assertEqual(prose, "Split and rejoined.\n")
        self.assertNotIn(TRACKED_FORMATTING, meta["warnings"])
        # Not joinable: the deletion still warns, though the insertion alone would not.
        _, meta = self.extract(paragraph("Before.") + both)
        self.assertIn(TRACKED_FORMATTING, meta["warnings"])

    def test_a_deleted_paragraph_still_drops_out(self) -> None:
        deleted = (f'<w:p><w:pPr>{mark()}</w:pPr><w:del w:id="99" w:author="Ada"><w:r><w:delText>Gone.</w:delText>'
                   "</w:r></w:del></w:p>")
        prose, meta = self.extract(paragraph("Kept.") + deleted + paragraph("Also kept."))
        self.assertEqual(prose, "Kept.\n\nAlso kept.\n")
        self.assertNotIn(TRACKED_FORMATTING, meta["warnings"])
        self.assertEqual([entry["kind"] for entry in meta["review"]], ["del"])

    def test_notes_and_headers_join_within_their_own_story(self) -> None:
        header = f'<w:hdr xmlns:w="{W}">{marked("Head ")}{paragraph("line.")}</w:hdr>'
        footnotes = (f'<w:footnotes xmlns:w="{W}"><w:footnote w:id="1">{marked("Note ")}{paragraph("text.")}'
                     f'</w:footnote><w:footnote w:id="2">{marked("Last note.")}</w:footnote></w:footnotes>')
        body = (f'<w:p>{run("Body")}<w:r><w:footnoteReference w:id="1"/></w:r></w:p>'
                '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>')
        prose, meta = self.extract(body, extra={"word/header1.xml": header, "word/footnotes.xml": footnotes},
                                   relationships=rel("headerRef", "header", "header1.xml")
                                   + rel("footnotes", "footnotes", "footnotes.xml"))
        self.assertIn("Body[^footnote]\n\n[Footnote]\n\nNote text.\n\n[/Footnote]\n", prose)
        self.assertIn("## Unreferenced notes\n\n[Footnote]\n\nLast note.\n\n[/Footnote]\n", prose)
        self.assertIn("[Header]\n\nHead line.\n\n[/Header]\n", prose)
        # The second note's mark has no paragraph to join in its own note.
        self.assertIn(TRACKED_FORMATTING, meta["warnings"])

    def test_documents_without_paragraph_mark_changes_keep_their_companions(self) -> None:
        # Pinned from the companions Pilcrow wrote before #90: headings, a list, a table with two
        # paragraphs in a cell, a comment over a paragraph boundary, tracked text and a deleted
        # block, a run and a paragraph formatting change, a text box, a content control, an
        # equation, a footnote and a header.
        header = f'<w:hdr xmlns:w="{W}">{paragraph("Head")}{paragraph("Second head line")}</w:hdr>'
        footnotes = (f'<w:footnotes xmlns:w="{W}"><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r>'
                     f'{run(" A note.")}</w:p>{paragraph("More note.")}</w:footnote></w:footnotes>')
        body = (paragraph("Title", '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>')
                + list_item("First item.", "1") + list_item("Second item.", "1")
                + f'<w:p>{start("1")}{run("Commented start")}</w:p><w:p>{run("and end.")}{end("1")}</w:p>'
                + f'<w:p>{run("Kept ")}<w:ins w:id="5" w:author="Ada">{run("inserted")}</w:ins>'
                + '<w:del w:id="6" w:author="Ada"><w:r><w:delText>gone</w:delText></w:r></w:del>'
                + '<w:r><w:footnoteReference w:id="1"/></w:r></w:p>'
                + f'<w:del w:id="7" w:author="Ada">{paragraph("Deleted block.")}</w:del>'
                + paragraph("Bold now.", '<w:pPr><w:rPr><w:b/><w:rPrChange w:id="8" w:author="Ada"><w:rPr/>'
                                         "</w:rPrChange></w:rPr></w:pPr>")
                + paragraph("Centred.", '<w:pPr><w:jc w:val="center"/><w:pPrChange w:id="9" w:author="Ada">'
                                        "<w:pPr/></w:pPrChange></w:pPr>")
                + "<w:tbl><w:tr><w:tc>" + paragraph("Cell one.") + paragraph("Cell two.") + "</w:tc></w:tr></w:tbl>"
                + anchored("Box:", modern_text_box(paragraph("Inside.") + paragraph("Inside two.")))
                + f"<w:sdt><w:sdtPr/><w:sdtContent>{paragraph('Controlled.')}</w:sdtContent></w:sdt>"
                + equation("y") + paragraph("After math.")
                + '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>')
        relationships = (COMMENTS_REL + NUMBERING_REL + rel("headerRef", "header", "header1.xml")
                         + rel("footnotes", "footnotes", "footnotes.xml"))
        extra = {"word/comments.xml": comments_part({"1": "Check."}), "word/header1.xml": header,
                 "word/footnotes.xml": footnotes,
                 "word/numbering.xml": numbering(abstract_num("0", level(0)), num("1", "0"))}
        make_docx(self.path, body, extra=extra, relationships=relationships)
        self.assertEqual(extract_outputs(self.path), {
            # Re-pinned when notes moved after their reference without their ID (#92); metadata did not move.
            ".prose.md": "4978b958a535b2d23ffc05146d07fd84bf3411e09c072d91aeb7c7adc0271bf2",
            ".meta.json": "9f6f8a6133dc8486618c559d06294233b9cc7988737be5fe7357f959348e5869",
        })


NOTES_RELS = rel("footnotes", "footnotes", "footnotes.xml") + rel("endnotes", "endnotes", "endnotes.xml")
MISSING_NOTE_NOTE = "Some footnote or endnote references have no matching note."
UNREFERENCED_NOTE_NOTE = ("Some footnotes or endnotes are not referenced where the document shows them; "
                          "they are listed under Unreferenced notes at the end of prose.")


def note_ref(note_id: str, kind: str = "footnote") -> str:
    return f'<w:r><w:{kind}Reference w:id="{note_id}"/></w:r>'


def note(note_id: str, text: str, kind: str = "footnote") -> str:
    """A note as Word writes it: its own reference mark, then a space and its text."""
    return (f'<w:{kind} w:id="{note_id}"><w:p><w:r><w:{kind}Ref/></w:r>{run(" " + text) if text else ""}'
            f'</w:p></w:{kind}>')


def notes_part(*notes: str, kind: str = "footnote", first: int = -1) -> str:
    """A notes part: Word's separator and continuation separator, numbered from ``first``, then ``notes``."""
    separators = (f'<w:{kind} w:type="separator" w:id="{first}"><w:p><w:r><w:separator/></w:r></w:p></w:{kind}>'
                  f'<w:{kind} w:type="continuationSeparator" w:id="{first + 1}"><w:p><w:r><w:continuationSeparator/>'
                  f'</w:r></w:p></w:{kind}>')
    return f'<w:{kind}s xmlns:w="{W}">{separators}{"".join(notes)}</w:{kind}s>'


def noted_docx(path: Path, body: str, footnotes: list[tuple[str, str]], endnotes: list[tuple[str, str]] | None = None,
               *, first: int = -1, extra: dict[str, str] | None = None, relationships: str = "") -> None:
    """A DOCX whose footnotes and endnotes parts hold ``(ID, text)`` notes after separators numbered from ``first``."""
    parts = {"word/footnotes.xml": notes_part(*(note(i, t) for i, t in footnotes), first=first),
             "word/endnotes.xml": notes_part(*(note(i, t, "endnote") for i, t in endnotes or []), kind="endnote", first=first),
             **(extra or {})}
    make_docx(path, body, extra=parts, relationships=NOTES_RELS + relationships)


def claim(text: str, *refs: str, kind: str = "footnote") -> str:
    return f"<w:p>{run(text)}{''.join(note_ref(r, kind) for r in refs)}</w:p>"


TABLE_STRUCTURE = "Tracked table structure changes are only partially represented; inspect the DOCX."


def tracked_row(kind: str, cells: str, author: str = "Rev") -> str:
    """A table row whose w:trPr records it as a tracked ``kind`` (ins or del)."""
    return f'<w:tr><w:trPr><w:{kind} w:id="80" w:author="{author}"/></w:trPr>{cells}</w:tr>'


def deleted(text: str, author: str = "Rev") -> str:
    return f'<w:del w:id="81" w:author="{author}"><w:r><w:delText>{escape(text)}</w:delText></w:r></w:del>'


def zotero_deletion(display: str = "(Smith 2020)") -> str:
    """A Zotero citation field deleted with Track Changes on: its code is w:delInstrText."""
    return ('<w:del w:id="82" w:author="Rev"><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            '<w:r><w:delInstrText xml:space="preserve"> ADDIN ZOTERO_ITEM CSL_CITATION {} </w:delInstrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
            f'<w:r><w:delText>{escape(display)}</w:delText></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:del>')


class TrackedRowAndFieldDeletionTests(unittest.TestCase):
    """Tracked row insertions and deletions and tracked field deletions (#94)."""

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-tracked-rows-")
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "essay.docx"

    def extract(self, body: str, *, extra: dict[str, str] | None = None, relationships: str = "") -> tuple[str, dict[str, Any]]:
        from pilcrow.extract import extract

        make_docx(self.path, body, extra=extra, relationships=relationships)
        result = extract(self.path)
        return result.prose, result.metadata

    def table(self, *rows: str) -> str:
        return f"<w:tbl><w:tr><w:tc>{paragraph('A')}</w:tc></w:tr>{''.join(rows)}</w:tbl>"

    KEPT_ROW = "[Table]\n\n| A |\n\n[/Table]\n"

    def test_a_deleted_rows_tracked_deletion_is_recorded(self) -> None:
        prose, meta = self.extract(self.table(tracked_row("del", f"<w:tc><w:p>{deleted('B')}</w:p></w:tc>")))
        self.assertEqual(prose, self.KEPT_ROW)
        self.assertEqual(meta["review"], [{"kind": "del", "author": "Rev", "text": "B", "part": "word/document.xml"}])
        self.assertEqual(meta["fields"], [])
        self.assertNotIn(TABLE_STRUCTURE, meta["warnings"])
        self.assertNotIn(TRACKED_FORMATTING, meta["warnings"])
        self.assertEqual(generic_warnings(meta), [])

    def test_a_deleted_rows_deleted_paragraph_marks_do_not_warn(self) -> None:
        # As Word writes a deleted row: each cell paragraph's mark is a tracked deletion too.
        cells = "".join(f'<w:tc><w:p><w:pPr>{mark()}</w:pPr>{deleted(text)}</w:p></w:tc>' for text in ("B", "C"))
        prose, meta = self.extract(self.table(tracked_row("del", cells)))
        self.assertEqual(prose, self.KEPT_ROW)
        self.assertEqual([(e["kind"], e["text"]) for e in meta["review"]], [("del", "B"), ("del", "C")])
        self.assertNotIn(TRACKED_FORMATTING, meta["warnings"])
        self.assertNotIn(TABLE_STRUCTURE, meta["warnings"])
        # The same marks in a row that is not deleted still warn: they have no paragraph to join.
        _, meta = self.extract(self.table(f"<w:tr>{cells}</w:tr>"))
        self.assertIn(TRACKED_FORMATTING, meta["warnings"])

    def test_a_deleted_rows_changes_are_recorded_in_document_order(self) -> None:
        cells = (f"<w:tc><w:p>{deleted('one', 'Ada')}</w:p></w:tc>"
                 f'<w:tc><w:p><w:moveFrom w:id="83" w:author="Bo"><w:r><w:delText>two</w:delText></w:r></w:moveFrom>'
                 f"</w:p><w:tbl><w:tr><w:tc><w:p>{deleted('three', 'Cy')}</w:p></w:tc></w:tr></w:tbl><w:p/></w:tc>")
        body = (f'<w:p>{run("Before.")}{deleted(" gone", "Ann")}</w:p>' + self.table(tracked_row("del", cells))
                + f'<w:p><w:ins w:id="84" w:author="Dee">{run("After.")}</w:ins></w:p>')
        prose, meta = self.extract(body)
        self.assertEqual(prose, "Before.\n\n" + self.KEPT_ROW + "\nAfter.\n")
        self.assertEqual([(e["kind"], e["author"], e["text"]) for e in meta["review"]], [
            ("del", "Ann", "gone"), ("del", "Ada", "one"), ("moveFrom", "Bo", "two"), ("del", "Cy", "three"),
            ("ins", "Dee", "After.")])
        self.assertNotIn(TABLE_STRUCTURE, meta["warnings"])
        self.assertNotIn(TRACKED_FORMATTING, meta["warnings"])

    def test_a_deleted_row_with_text_outside_a_deletion_still_warns(self) -> None:
        rows = {
            "plain text": f"<w:tc>{paragraph('Untracked.')}</w:tc>",
            "beside a deletion": f"<w:tc><w:p>{deleted('B')}{run('Untracked.')}</w:p></w:tc>",
            "an insertion": f'<w:tc><w:p><w:ins w:id="85" w:author="Ada">{run("New.")}</w:ins></w:p></w:tc>',
            "a symbol": '<w:tc><w:p><w:r><w:sym w:font="Symbol" w:char="F061"/></w:r></w:p></w:tc>',
            "a non-breaking hyphen": "<w:tc><w:p><w:r><w:noBreakHyphen/></w:r></w:p></w:tc>",
            "a soft hyphen": "<w:tc><w:p><w:r><w:softHyphen/></w:r></w:p></w:tc>",
        }
        for case, cells in rows.items():
            with self.subTest(case=case):
                prose, meta = self.extract(self.table(tracked_row("del", cells)))
                self.assertEqual(prose, self.KEPT_ROW)
                self.assertIn(TABLE_STRUCTURE, meta["warnings"])
                self.assertNotIn(TRACKED_FORMATTING, meta["warnings"])
        # The insertion inside the deleted row is still recorded, as it is anywhere else.
        _, meta = self.extract(self.table(tracked_row("del", rows["an insertion"])))
        self.assertEqual([(e["kind"], e["author"], e["text"]) for e in meta["review"]], [("ins", "Ada", "New.")])
        # Whitespace, empty cells and paragraph marks are not visible text.
        _, meta = self.extract(self.table(tracked_row("del", f"<w:tc><w:p>{run(' ')}</w:p></w:tc><w:tc><w:p/></w:tc>")))
        self.assertNotIn(TABLE_STRUCTURE, meta["warnings"])
        self.assertEqual(meta["review"], [])

    def test_a_deleted_rows_empty_alternate_content_does_not_clear_the_warning(self) -> None:
        # Plain text before an AlternateContent whose chosen branch holds no visible text
        # outside a deletion must keep the warning and still record the branch's deletion.
        alt = (f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="wps">'
               f'<w:txbxContent><w:p>{deleted("Box gone", "Ada")}</w:p></w:txbxContent>'
               f"</mc:Choice></mc:AlternateContent>")
        cells = f"<w:tc><w:p><w:r><w:t>Untracked.</w:t>{alt}</w:r></w:p></w:tc>"
        prose, meta = self.extract(self.table(tracked_row("del", cells)))
        self.assertEqual(prose, self.KEPT_ROW)
        self.assertIn(TABLE_STRUCTURE, meta["warnings"])
        self.assertEqual([(e["kind"], e["author"], e["text"]) for e in meta["review"]], [("del", "Ada", "Box gone")])

    def test_a_comment_in_a_deleted_row_keeps_its_anchor(self) -> None:
        cells = f"<w:tc><w:p>{start('1')}{deleted('B')}{end('1')}</w:p></w:tc>"
        _, meta = self.extract(self.table(tracked_row("del", cells)),
                               extra={"word/comments.xml": comments_part({"1": "Why?"})}, relationships=COMMENTS_REL)
        comments = [entry for entry in meta["review"] if entry["kind"] == "comment"]
        self.assertEqual([(c["text"], c["anchor"]) for c in comments], [("Why?", "")])
        self.assertNotIn(TABLE_STRUCTURE, meta["warnings"])

    def test_an_inserted_row_does_not_warn(self) -> None:
        cells = f'<w:tc><w:p><w:ins w:id="86" w:author="Rev">{run("B")}</w:ins></w:p></w:tc>'
        prose, meta = self.extract(self.table(tracked_row("ins", cells)))
        self.assertEqual(prose, "[Table]\n\n| A |\n| B |\n\n[/Table]\n")
        self.assertEqual(meta["review"], [{"kind": "ins", "author": "Rev", "text": "B", "part": "word/document.xml"}])
        self.assertNotIn(TRACKED_FORMATTING, meta["warnings"])
        self.assertNotIn(TABLE_STRUCTURE, meta["warnings"])
        self.assertEqual(generic_warnings(meta), [])

    def test_a_tracked_field_deletion_does_not_warn(self) -> None:
        prose, meta = self.extract(f'<w:p>{run("See ")}{zotero_deletion()}{run("here.")}</w:p>')
        self.assertEqual(prose, "See here.\n")
        self.assertEqual(meta["fields"], [])
        self.assertEqual(meta["review"], [{"kind": "del", "author": "Rev", "text": "(Smith 2020)",
                                           "part": "word/document.xml"}])
        self.assertEqual(generic_warnings(meta), [])
        self.assertFalse([w for w in meta["warnings"] if "delInstrText" in w], meta["warnings"])

    def test_row_formatting_and_cell_changes_still_warn(self) -> None:
        changes = {
            "trPrChange": ('<w:tr><w:trPr><w:cantSplit/><w:trPrChange w:id="87" w:author="Rev"><w:trPr/>'
                           f"</w:trPrChange></w:trPr><w:tc>{paragraph('B')}</w:tc></w:tr>"),
            "trPrChange in an inserted row": tracked_row("ins", f"<w:tc>{paragraph('B')}</w:tc>").replace(
                "</w:trPr>", '<w:trPrChange w:id="88" w:author="Rev"><w:trPr/></w:trPrChange></w:trPr>'),
        }
        for kind in ("cellIns", "cellDel", "cellMerge"):
            changes[kind] = (f'<w:tr><w:tc><w:tcPr><w:{kind} w:id="89" w:author="Rev"/></w:tcPr>'
                             f"{paragraph('B')}</w:tc></w:tr>")
        for case, row in changes.items():
            with self.subTest(case=case):
                self.assertIn(TRACKED_FORMATTING, self.extract(self.table(row))[1]["warnings"])

    def test_documents_without_tracked_rows_or_field_deletions_keep_their_companions(self) -> None:
        # Pinned from the companions Pilcrow wrote before #94 (re-pinned when the PAGE field's result
        # became [PAGE], #96): tracked insertion, deletion and move,
        # a field, and a table with row and cell properties.
        body = (f'<w:p>{run("Kept ")}<w:ins w:id="1" w:author="Ada">{run("added")}</w:ins>{deleted(" gone", "Ben")}</w:p>'
                + '<w:p><w:moveFrom w:id="2" w:author="Cy"><w:r><w:delText>moved</w:delText></w:r></w:moveFrom>'
                + '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>'
                + f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>{run("3")}<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
                + '<w:tbl><w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:w="100" w:type="dxa"/></w:tcPr>'
                + f'<w:p><w:del w:id="3" w:author="Dee"><w:r><w:delText>cell</w:delText></w:r></w:del>{run("Cell.")}</w:p>'
                + "</w:tc></w:tr></w:tbl>")
        make_docx(self.path, body)
        self.assertEqual(extract_outputs(self.path), {
            # Re-pinned when single-line table rows became one line (#111); metadata did not move.
            ".prose.md": "655df5c7e91327ce402aa59a7657eb0f58cee1ccf3208e1fadb2c9fda7646dc3",
            ".meta.json": "f424c6f8c1edd7446015dce07aa09a3b5aba73a1548c0b3778e5ff62167a08f4",
        })


class VolatileFieldTests(unittest.TestCase):
    """Dates, page numbers and document statistics from fields read as [DATE], [PAGE], … (#96),
    because Word and LibreOffice recompute them on open, print or save."""

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-volatile-fields-")
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "essay.docx"

    def extract(self, body: str, *, extra: dict[str, str] | None = None, relationships: str = "") -> tuple[str, dict[str, Any]]:
        from pilcrow.extract import extract

        make_docx(self.path, body, extra=extra, relationships=relationships)
        result = extract(self.path)
        return result.prose, result.metadata

    def test_the_reproduction_reads_as_tokens(self) -> None:
        from pilcrow.extract import extract

        volatile_docx(self.path)
        result = extract(self.path)
        self.assertEqual(result.prose, "Signed on [DATE].\n\nSee section 2 on page [PAGEREF].\n\n"
                                       "[Footer]\n\nPage [PAGE] of [NUMPAGES]\n\n[/Footer]\n")
        self.assertIn(VOLATILE_FIELD_NOTE, result.metadata["warnings"])
        self.assertEqual(result.metadata["fields"], [
            field_entry('DATE \\@ "d MMMM yyyy"'), field_entry(r"PAGEREF _Ref1 \h"),
            field_entry("PAGE", "footer"), field_entry("NUMPAGES", "footer")])

    def test_refreshed_results_leave_companions_byte_identical(self) -> None:
        # What a re-open the next day plus one added page does to the cached results, and what a
        # LibreOffice save without edits does to the DATE and NUMPAGES results.
        from pilcrow.extract import extract

        volatile_docx(self.path)
        before = extract(self.path).outputs()
        for date, ref_page, pages in (("2 December 2026", "4", "13"), ("2 December 2026", "3", "1")):
            volatile_docx(self.path, date, ref_page, pages)
            self.assertEqual(extract(self.path).outputs(), before)

    def test_every_volatile_command_reads_as_its_token(self) -> None:
        commands = ("DATE TIME SAVEDATE PRINTDATE EDITTIME REVNUM PAGE NUMPAGES SECTIONPAGES SECTION PAGEREF "
                    "NUMWORDS NUMCHARS FILESIZE").split()
        body = "".join("<w:p>" + complex_field(code(f" {command} "), run("42")) + "</w:p>" for command in commands)
        prose, _ = self.extract(body)
        self.assertEqual(prose, "\n\n".join(f"[{command}]" for command in commands) + "\n")

    def test_commands_match_case_insensitively_and_the_token_is_uppercase(self) -> None:
        merge = complex_field(code(r" Page \* MERGEFORMAT "), run("2"))
        body = (f'<w:p>{run("A ")}{complex_field(code(" page "), run("1"))}</w:p>'
                f'<w:p>{run("B ")}{merge}</w:p>'
                f'<w:p>{run("C ")}<w:fldSimple w:instr=" date &quot;yyyy&quot; "><w:r><w:t>2026</w:t></w:r></w:fldSimple></w:p>')
        prose, meta = self.extract(body)
        self.assertEqual(prose, "A [PAGE]\n\nB [PAGE]\n\nC [DATE]\n")
        # Metadata keeps the command as written.
        self.assertEqual([field["command"] for field in meta["fields"]], ["page", "Page", "date"])

    def test_mergeformat_does_not_change_a_fields_fingerprint(self) -> None:
        # #172: LibreOffice drops Word's default \* MERGEFORMAT switch, which only keeps the
        # result's manual formatting on update; the fingerprint ignores it, nothing else does.
        def fields(*instructions: str) -> list[dict[str, Any]]:
            body = "".join("<w:p>" + complex_field(code(f" {instruction} "), run("1")) + "</w:p>"
                           for instruction in instructions)
            return self.extract(body)[1]["fields"]

        same = ("PAGE", r"PAGE \* MERGEFORMAT", r"PAGE \*MERGEFORMAT", r"PAGE \* mergeformat",
                r"PAGE \* MERGEFORMATINET", r"PAGE  \*   MERGEFORMAT  ", r"\* MERGEFORMAT PAGE")
        recorded = fields(*same)
        self.assertEqual({entry["sha256"] for entry in recorded}, {field_entry("PAGE")["sha256"]})
        # The recorded command is still the instruction's first word.
        self.assertEqual([entry["command"] for entry in recorded], ["PAGE"] * 6 + ["\\*"])
        # Other format switches can change the shown result, so they still count.
        for instruction in (r"PAGE \* roman", r"PAGE \* CHARFORMAT", r"PAGE \* Upper", r"PAGE \# 0"):
            with self.subTest(instruction=instruction):
                self.assertEqual(fields(instruction), [field_entry(instruction)])
        # Only the switch goes: a later switch keeps its place, and a quoted argument holding
        # the switch's text keeps it.
        self.assertEqual(fields(r'DATE \* MERGEFORMAT \@ "d MMMM"')[0]["sha256"],
                         field_entry(r'DATE \@ "d MMMM"')["sha256"])
        quoted = r'HYPERLINK "https://example.invalid/a\* MERGEFORMAT"'
        self.assertEqual(fields(quoted), [field_entry(quoted)])
        self.assertNotEqual(field_entry(quoted)["sha256"], field_entry('HYPERLINK "https://example.invalid/a"')["sha256"])
        # A \* switch whose argument is something else is not the MERGEFORMAT switch.
        self.assertEqual(fields(r"PAGE \* MERGEFORMATX"), [field_entry(r"PAGE \* MERGEFORMATX")])

    def test_non_volatile_results_still_render(self) -> None:
        body = ("<w:p>" + run("See ") + complex_field(code(r" REF _Ref1 \h "), run("section 2")) + "</w:p>"
                "<w:p>" + run("Note ") + complex_field(code(r" NOTEREF _Ref2 \h "), run("3")) + "</w:p>"
                '<w:p><w:fldSimple w:instr=" ADDIN ZOTERO_ITEM CSL_CITATION {} "><w:r><w:t>(Smith, 2024)</w:t></w:r>'
                "</w:fldSimple></w:p>"
                "<w:p>" + complex_field(code(" CREATEDATE "), run("1 May 2020")) + "</w:p>"
                "<w:p>" + complex_field(code(" FILENAME "), run("essay.docx")) + "</w:p>")
        prose, meta = self.extract(body)
        self.assertEqual(prose, "See section 2\n\nNote 3\n\n(Smith, 2024)\n\n1 May 2020\n\nessay.docx\n")
        self.assertNotIn(VOLATILE_FIELD_NOTE, meta["warnings"])
        self.assertNotIn(SEQ_FIELD_NOTE, meta["warnings"])

    def test_a_tocs_entries_render_and_only_its_page_numbers_are_tokens(self) -> None:
        entries = "".join(
            "<w:p>" + run(title) + "<w:r><w:tab/></w:r>" + complex_field(code(f" PAGEREF {bookmark} \\h "), run(page))
            + "</w:p>" for title, bookmark, page in (("Introduction", "_Toc1", "1"), ("Method", "_Toc2", "4")))
        body = ("<w:p>" + field_char("begin") + code(r' TOC \o "1-3" \h ') + field_char("separate") + "</w:p>"
                + entries + "<w:p>" + field_char("end") + "</w:p>")
        prose, meta = self.extract(body)
        self.assertEqual(prose, "Introduction [PAGEREF]\n\nMethod [PAGEREF]\n")
        self.assertEqual([field["command"] for field in meta["fields"]], ["PAGEREF", "PAGEREF", "TOC"])

    def test_everything_in_a_volatile_result_is_hidden_behind_the_token(self) -> None:
        result = run("1") + "<w:r><w:br/><w:tab/></w:r>" + symbol() + complex_field(code(" QUOTE "), run("x"))
        prose, meta = self.extract(f'<w:p>{run("Page ")}{complex_field(code(" PAGE "), result)}{run(" end")}</w:p>')
        self.assertEqual(prose, "Page [PAGE] end\n")
        self.assertEqual([field["command"] for field in meta["fields"]], ["QUOTE", "PAGE"])

    def test_a_volatile_field_without_a_separate_shows_nothing(self) -> None:
        prose, meta = self.extract(f'<w:p>{run("Page ")}{field_char("begin")}{code(" PAGE ")}{field_char("end")}</w:p>')
        self.assertEqual(prose, "Page\n")
        self.assertNotIn(VOLATILE_FIELD_NOTE, meta["warnings"])

    def test_a_volatile_field_nested_in_a_code_or_deleted_shows_nothing(self) -> None:
        simple = '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>'
        nested = complex_field(code(" IF ") + simple + code(' > 2 "a" "b" '), run("b"))
        prose, meta = self.extract(f'<w:p>{run("Terms. ")}{continued()}</w:p><w:p>{nested}</w:p>')
        self.assertEqual(prose, "Terms.\nContinued on next page\n\nb\n")
        self.assertNotIn(VOLATILE_FIELD_NOTE, meta["warnings"])
        deleted_field = ('<w:del w:id="7" w:author="Ada"><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                         '<w:r><w:delInstrText xml:space="preserve"> DATE </w:delInstrText></w:r>'
                         '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:delText>1 May</w:delText></w:r>'
                         '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:del>')
        prose, meta = self.extract(f'<w:p>{run("Dated ")}{deleted_field}{run("today")}</w:p>')
        self.assertEqual(prose, "Dated today\n")
        self.assertNotIn(VOLATILE_FIELD_NOTE, meta["warnings"])
        # The deletion's own text reads as prose would have shown it.
        self.assertEqual([(entry["kind"], entry["text"]) for entry in meta["review"]], [("del", "[DATE]")])

    def test_comment_anchors_and_tracked_change_text_use_the_token(self) -> None:
        def body(date: str) -> str:
            inserted = (f'<w:ins w:id="5" w:author="Ada">{run("Signed ")}'
                        f'{complex_field(code(" DATE "), run(date))}</w:ins>')
            # A refreshed result tracked as a change inside the field's result.
            refreshed = complex_field(code(" PAGE "), deleted("1", "Ben")
                                      + f'<w:ins w:id="6" w:author="Ben">{run(date[:1])}</w:ins>')
            simple = (f'<w:ins w:id="8" w:author="Cy"><w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>{date[:1]}</w:t>'
                      '</w:r></w:fldSimple></w:ins>')
            # The same inside a simple field's result.
            simple_refreshed = ('<w:fldSimple w:instr=" SECTIONPAGES ">' + deleted("1", "Dee")
                                + f'<w:ins w:id="9" w:author="Dee">{run(date[:1])}</w:ins></w:fldSimple>')
            return (f'<w:p>{start("1")}{run("On ")}{complex_field(code(" DATE "), run(date))}{end("1")}</w:p>'
                    f'<w:p>{inserted}</w:p><w:p>{run("Page ")}{refreshed}{run(" of ")}{simple}</w:p>'
                    f'<w:p>{run("Section pages ")}{simple_refreshed}</w:p>')

        extra = {"word/comments.xml": comments_part({"1": "Check the date."})}
        prose, meta = self.extract(body("1 May 2026"), extra=extra, relationships=COMMENTS_REL)
        self.assertEqual(prose, "On [DATE]\n\nSigned [DATE]\n\nPage [PAGE] of [NUMPAGES]\n\nSection pages [SECTIONPAGES]\n")
        (comment,) = [entry for entry in meta["review"] if entry["kind"] == "comment"]
        self.assertEqual(comment["anchor"], "On [DATE]")
        self.assertEqual([(entry["kind"], entry["text"]) for entry in meta["review"] if entry["kind"] != "comment"],
                         [("ins", "Signed [DATE]"), ("del", ""), ("ins", ""), ("ins", "[NUMPAGES]"), ("del", ""), ("ins", "")])
        from pilcrow.extract import extract

        before = extract(self.path).outputs()
        make_docx(self.path, body("2 June 2026"), extra=extra, relationships=COMMENTS_REL)
        self.assertEqual(extract(self.path).outputs(), before)

    def test_tracked_changes_spanning_a_volatile_field_boundary_keep_the_token(self) -> None:
        from pilcrow.extract import extract

        def body(date: str) -> str:
            # Insertion starts in the field's code and contains its separate, cached result and end.
            over_separate = (f'<w:p>{field_char("begin")}{code(" DATE ")}'
                             f'<w:ins w:id="10" w:author="Ada">{field_char("separate")}{run(date)}{field_char("end")}</w:ins></w:p>')
            # Insertion starts in the field's result, crosses its end, and adds text after it.
            over_end = (f'<w:p>{field_char("begin")}{code(" DATE ")}{field_char("separate")}'
                        f'<w:ins w:id="11" w:author="Ben">{run(date)}{field_char("end")}{run(" signed")}</w:ins></w:p>')
            return over_separate + over_end

        prose, meta = self.extract(body("1 May 2026"))
        self.assertEqual(prose, "[DATE]\n\n[DATE] signed\n")
        self.assertEqual([(entry["kind"], entry["author"], entry["text"]) for entry in meta["review"]],
                         [("ins", "Ada", "[DATE]"), ("ins", "Ben", "signed")])
        before = extract(self.path).outputs()
        make_docx(self.path, body("2 June 2026"))
        self.assertEqual(extract(self.path).outputs(), before)

    def test_a_volatile_field_in_a_comment_reads_as_its_token(self) -> None:
        comments = (f'<w:comments xmlns:w="{W}"><w:comment w:id="1" w:author="Ada"><w:p>{run("Seen on ")}'
                    f'{complex_field(code(" DATE "), run("1 May"))}</w:p></w:comment></w:comments>')
        _, meta = self.extract(f'<w:p>{start("1")}{run("Text")}{end("1")}</w:p>',
                               extra={"word/comments.xml": comments}, relationships=COMMENTS_REL)
        (comment,) = [entry for entry in meta["review"] if entry["kind"] == "comment"]
        self.assertEqual(comment["text"], "Seen on [DATE]")

    def test_documents_without_volatile_fields_keep_their_companions(self) -> None:
        # Pinned from the companions Pilcrow wrote before #96: REF, NOTEREF, a locked SEQ and one
        # with a \\r reset (pinned from v0.1.11, before #100), a citation, a TOC whose entries carry
        # no page numbers, a hyperlink field, a comment over a field and tracked changes around one.
        toc = ("<w:p>" + field_char("begin") + code(r' TOC \o "1-3" \n ') + field_char("separate")
               + run("Introduction") + "</w:p><w:p>" + run("Method") + field_char("end") + "</w:p>")
        link = complex_field(code(' HYPERLINK "https://example.invalid" '), run("site"))
        body = ("<w:p>" + start("1") + run("See ") + complex_field(code(r" REF _Ref1 \h "), run("section 2")) + end("1")
                + "</w:p><w:p>" + run("Figure ") + locked_field(code(r" SEQ Figure \* ARABIC "), run("3"))
                + run(" and ") + complex_field(code(r" SEQ Table \r 5 "), run("5"))
                + run(", note ") + complex_field(code(r" NOTEREF _Ref2 \h "), run("2")) + "</w:p>"
                '<w:p><w:fldSimple w:instr=" ADDIN ZOTERO_ITEM CSL_CITATION {} "><w:r><w:t>(Smith, 2024)</w:t></w:r>'
                "</w:fldSimple></w:p>" + toc + "<w:p>" + link + "</w:p>"
                '<w:p><w:ins w:id="5" w:author="Ada">' + complex_field(code(" CREATEDATE "), run("1 May 2020"))
                + "</w:ins>" + deleted(" old", "Ben") + "</w:p>")
        make_docx(self.path, body, extra={"word/comments.xml": comments_part({"1": "Check."})},
                  relationships=COMMENTS_REL)
        # The .meta.json pin moved once in #120, which records the HYPERLINK field in hyperlinks
        # metadata; without that entry the metadata is still byte-identical to the earlier pin.
        self.assertEqual(extract_outputs(self.path), {
            ".prose.md": "54a90da6834f165dab50cd3e24738ec564878dd9a411347f453f2f047ebfb109",
            ".meta.json": "b149da361f0dc083d50e88d52747d4fbce7a9dcca6d13f251fec8520ff3235b3",
        })
        from pilcrow.extract import extract

        metadata = extract(self.path).metadata
        self.assertEqual(metadata["hyperlinks"], [{"text": "site", "target": "https://example.invalid",
                                                   "part": "word/document.xml"}])
        before = json.dumps({**metadata, "hyperlinks": []}, ensure_ascii=False, indent=2, sort_keys=True) + "\n"
        self.assertEqual(hashlib.sha256(before.encode("utf-8")).hexdigest(),
                         "099f0677bb1155968eaf091e640d1a80e572ac8a3624d72063fe5f0ec5f844b2")


class HyperlinkFieldTests(unittest.TestCase):
    """HYPERLINK fields are recorded in hyperlinks metadata like a w:hyperlink (#120): their
    result as prose shows it and their destination from the instruction."""

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-hyperlink-fields-")
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "essay.docx"

    def extract(self, body: str, *, extra: dict[str, str] | None = None, relationships: str = "") -> tuple[str, dict[str, Any]]:
        from pilcrow.extract import extract

        make_docx(self.path, body, extra=extra, relationships=relationships)
        result = extract(self.path)
        return result.prose, result.metadata

    @staticmethod
    def link(text: str, target: str, part: str = "word/document.xml") -> dict[str, str]:
        return {"text": text, "target": target, "part": part}

    @staticmethod
    def simple(instruction: str, result: str) -> str:
        instr = escape(instruction, {'"': "&quot;"})
        return f'<w:fldSimple w:instr="{instr}">{run(result)}</w:fldSimple>'

    def test_targets_from_instructions(self) -> None:
        from pilcrow.extract import hyperlink_target

        cases = {
            ' HYPERLINK "https://example.invalid/a" ': "https://example.invalid/a",
            " HYPERLINK https://example.invalid/a ": "https://example.invalid/a",
            ' HYPERLINK "C:\\\\Docs\\\\a \\"draft\\".docx" ': 'C:\\Docs\\a "draft".docx',
            ' HYPERLINK \\l "_Toc1" ': "#_Toc1",
            ' HYPERLINK "https://example.invalid/b" \\l "top" ': "https://example.invalid/b#top",
            ' HYPERLINK "https://example.invalid/b" \\L "top" ': "https://example.invalid/b#top",
            ' HYPERLINK \\l "top" "https://example.invalid/b" ': "https://example.invalid/b#top",
            ' HYPERLINK "https://example.invalid/c" \\o "A tip" \\t "_blank" ': "https://example.invalid/c",
            ' HYPERLINK \\o "tip" \\m \\n \\h "https://example.invalid/d" \\* MERGEFORMAT ': "https://example.invalid/d",
            " HYPERLINK ": "",
            " HYPERLINK \\o \"tip\" ": "",
            ' hyperlink "https://example.invalid/e" ': "https://example.invalid/e",
            ' HyperLink "https://example.invalid/f" \\l "x" ': "https://example.invalid/f#x",
            ' HYPERLINK "https://example.invalid/g" "second" ': "https://example.invalid/g",
            ' HYPERLINK "https://example.invalid/unterminated': "https://example.invalid/unterminated",
        }
        for instruction, target in cases.items():
            with self.subTest(instruction=instruction):
                self.assertEqual(hyperlink_target(instruction), target)
        for other in (" REF _Ref1 \\h ", " HYPERLINKS x ", ' INCLUDETEXT "a.docx" ', ""):
            with self.subTest(instruction=other):
                self.assertIsNone(hyperlink_target(other))

    def test_complex_and_simple_fields_are_links(self) -> None:
        field = complex_field(code(' HYPERLINK "https://example.invalid/a" '), run("our site"))
        simple = self.simple(' hyperlink "https://example.invalid/docs" \\o "Docs" ', "the docs")
        body = f'<w:p>{run("Visit ")}{field}{run(" or ")}{simple}</w:p>'
        prose, meta = self.extract(body)
        self.assertEqual(prose, "Visit our site or the docs\n")
        self.assertEqual(meta["hyperlinks"], [self.link("our site", "https://example.invalid/a"),
                                              self.link("the docs", "https://example.invalid/docs")])
        # Field metadata is what it was before #120.
        self.assertEqual(meta["fields"], [field_entry('HYPERLINK "https://example.invalid/a"'),
                                          field_entry('hyperlink "https://example.invalid/docs" \\o "Docs"')])

    def test_an_instruction_split_across_runs(self) -> None:
        parts = code(" HYPER") + code('LINK "https://exa') + code('mple.invalid/a" \\') + code('l "to') + code('p" ')
        result = run("our ") + "<w:r><w:br/></w:r>" + run("  site")
        _, meta = self.extract(f"<w:p>{complex_field(parts, result)}</w:p>")
        self.assertEqual(meta["hyperlinks"], [self.link("our site", "https://example.invalid/a#top")])

    def test_a_field_without_a_result_or_arguments(self) -> None:
        no_result = field_char("begin") + code(" HYPERLINK https://example.invalid/a ") + field_char("end")
        _, meta = self.extract(f'<w:p>{no_result}{complex_field(code(" HYPERLINK "), run("nowhere"))}</w:p>')
        self.assertEqual(meta["hyperlinks"], [self.link("", "https://example.invalid/a"), self.link("nowhere", "")])

    def test_a_link_nested_in_another_fields_code_is_recorded_without_text(self) -> None:
        nested = complex_field(code(" HYPERLINK https://example.invalid/hidden "), run("hidden"))
        simple = self.simple(" HYPERLINK https://example.invalid/also ", "also hidden")
        outer = complex_field(code(" IF 1 = 1 ") + nested + simple + code(' "" '), run("shown"))
        prose, meta = self.extract(f"<w:p>{outer}</w:p>")
        self.assertEqual(prose, "shown\n")
        self.assertEqual(meta["hyperlinks"], [self.link("", "https://example.invalid/hidden"),
                                              self.link("", "https://example.invalid/also")])

    def test_a_link_in_another_fields_result_shows_its_text(self) -> None:
        # A TOC entry as Word writes it: a HYPERLINK to the heading, holding a PAGEREF.
        entry = complex_field(code(' HYPERLINK \\l "_Toc1" '),
                              run("Introduction ") + complex_field(code(" PAGEREF _Toc1 \\h "), run("3")))
        toc = complex_field(code(' TOC \\o "1-3" \\h '), entry)
        prose, meta = self.extract(f"<w:p>{toc}</w:p>")
        self.assertEqual(prose, "Introduction [PAGEREF]\n")
        self.assertEqual(meta["hyperlinks"], [self.link("Introduction [PAGEREF]", "#_Toc1")])

    def test_links_follow_document_order_where_each_ends(self) -> None:
        field = complex_field(code(" HYPERLINK https://example.invalid/field "), run("field"))
        body = (f'<w:p><w:hyperlink w:anchor="first">{run("first")}</w:hyperlink>{field}'
                f'<w:hyperlink w:anchor="outer">{run("outer ")}{self.simple(" HYPERLINK https://example.invalid/inner ", "inner")}'
                f'</w:hyperlink></w:p><w:p>{run("Spans ")}{field_char("begin")}{code(" HYPERLINK #across ")}'
                f'{field_char("separate")}{run("two")}</w:p><w:p><w:hyperlink w:anchor="middle">{run("middle")}</w:hyperlink>'
                f'{run(" paragraphs")}{field_char("end")}</w:p>')
        _, meta = self.extract(body)
        self.assertEqual(meta["hyperlinks"], [
            self.link("first", "#first"), self.link("field", "https://example.invalid/field"),
            self.link("inner", "https://example.invalid/inner"), self.link("outer inner", "#outer"),
            self.link("middle", "#middle"), self.link("two middle paragraphs", "#across"),
        ])

    def test_links_in_other_stories_record_the_part_a_hyperlink_does(self) -> None:
        def links(name: str) -> str:
            field = complex_field(code(f" HYPERLINK \\l {name} "), run(name + " field"))
            return f'<w:p><w:hyperlink w:anchor="{name}">{run(name)}</w:hyperlink>{field}</w:p>'

        extra = {
            "word/header1.xml": f'<w:hdr xmlns:w="{W}">{links("header")}</w:hdr>',
            "word/footnotes.xml": f'<w:footnotes xmlns:w="{W}"><w:footnote w:id="1">{links("note")}</w:footnote></w:footnotes>',
        }
        relationships = (f'<Relationship Id="headerRef" Type="{R}/header" Target="header1.xml"/>'
                         f'<Relationship Id="footnotes" Type="{R}/footnotes" Target="footnotes.xml"/>')
        body = (anchored("Boxed:", modern_text_box(links("box")))
                + '<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'
                + '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>')
        _, meta = self.extract(body, extra=extra, relationships=relationships)
        by_name: dict[str, list[dict[str, str]]] = {}
        for entry in meta["hyperlinks"]:
            by_name.setdefault(entry["target"], []).append(entry)
        self.assertEqual(sorted(by_name), ["#box", "#header", "#note"])
        for name, entries in by_name.items():
            with self.subTest(story=name):
                hyperlink, field = entries
                self.assertEqual(hyperlink["text"], name[1:])
                self.assertEqual(field, {**hyperlink, "text": name[1:] + " field"})
        self.assertEqual(by_name["#note"][0]["part"], "word/footnotes.xml")
        self.assertEqual(by_name["#header"][0]["part"], "header")

    def test_a_field_link_and_a_hyperlink_with_the_same_label_and_target_read_the_same(self) -> None:
        field = complex_field(code(' HYPERLINK "https://example.invalid/a" '), run("site"))
        _, as_field = self.extract(f"<w:p>{field}</w:p>")
        _, as_hyperlink = self.extract(
            f'<w:p><w:hyperlink r:id="link">{run("site")}</w:hyperlink></w:p>',
            relationships=rel("link", "hyperlink", "https://example.invalid/a", external=True))
        self.assertEqual(as_field["hyperlinks"], as_hyperlink["hyperlinks"])


class SeqFieldTests(unittest.TestCase):
    """Caption numbers from SEQ fields read as [SEQ] (#100), because Word renumbers every later
    caption as soon as one is inserted; REF and NOTEREF keep their saved text."""

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-seq-fields-")
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "thesis.docx"

    def extract(self, body: str, *, extra: dict[str, str] | None = None, relationships: str = "") -> tuple[str, dict[str, Any]]:
        from pilcrow.extract import extract

        make_docx(self.path, body, extra=extra, relationships=relationships)
        result = extract(self.path)
        return result.prose, result.metadata

    def test_the_reproduction_reads_as_tokens(self) -> None:
        from pilcrow.extract import extract

        caption_docx(self.path, ["Setup", "Method", "Results"])
        result = extract(self.path)
        self.assertEqual(result.prose, "Figure [SEQ]: Setup.\n\nFigure [SEQ]: Method.\n\nFigure [SEQ]: Results.\n\n"
                                       "As Figure 3 shows, the rate rises.\n")
        self.assertIn(SEQ_FIELD_NOTE, result.metadata["warnings"])
        self.assertNotIn(VOLATILE_FIELD_NOTE, result.metadata["warnings"])
        # Field metadata records instructions, not results, so it is what it was before #100.
        self.assertEqual(result.metadata["fields"], [field_entry(r"SEQ Figure \* ARABIC")] * 3
                         + [field_entry(r"REF _Ref9 \h")])

    def test_renumbered_captions_leave_companions_byte_identical(self) -> None:
        from pilcrow.extract import extract

        caption_docx(self.path, ["Setup", "Method", "Results"])
        before = extract(self.path).outputs()
        for numbers in (["2", "3", "4"], ["1", "1", "1"], ["", "", ""]):
            caption_docx(self.path, ["Setup", "Method", "Results"], numbers=numbers)
            self.assertEqual(extract(self.path).outputs(), before)

    def test_simple_seq_fields_and_any_case_read_as_the_token(self) -> None:
        body = (f'<w:p>{run("Table ")}<w:fldSimple w:instr=" SEQ Table \\* ARABIC "><w:r><w:t>2</w:t></w:r>'
                f'</w:fldSimple>{run(": Data.")}</w:p>'
                f'<w:p>{run("Figure ")}{complex_field(code(" seq Figure "), run("7"))}</w:p>')
        prose, meta = self.extract(body)
        self.assertEqual(prose, "Table [SEQ]: Data.\n\nFigure [SEQ]\n")
        self.assertIn(SEQ_FIELD_NOTE, meta["warnings"])
        self.assertEqual([field["command"] for field in meta["fields"]], ["SEQ", "seq"])

    def test_a_hidden_seq_shows_nothing_and_adds_no_note(self) -> None:
        simple = '<w:fldSimple w:instr=" SEQ Chapter \\H "><w:r><w:t>1</w:t></w:r></w:fldSimple>'
        reset, hidden = code(r" SEQ Figure \r 1 \h "), code(r" SEQ Figure \h ")
        body = ("<w:p>" + run("Intro") + complex_field(reset, run("1")) + "</w:p>"
                "<w:p>" + run("Next") + complex_field(hidden, run("1")) + simple + run(" end") + "</w:p>")
        prose, meta = self.extract(body)
        # \h hides the result even with a \r reset, which would otherwise keep the saved text.
        self.assertEqual(prose, "Intro\n\nNext end\n")
        self.assertNotIn(SEQ_FIELD_NOTE, meta["warnings"])
        self.assertNotIn(VOLATILE_FIELD_NOTE, meta["warnings"])
        self.assertEqual(len(meta["fields"]), 3)

    def test_a_format_switch_overrides_the_hide_switch(self) -> None:
        # Word shows a \h SEQ field's result when a general format switch (\*) is also present.
        shown, locked = code(r" SEQ Figure \h \* ARABIC "), code(r" SEQ Figure \* roman \H ")
        simple = '<w:fldSimple w:instr=" SEQ Table \\h \\* ARABIC "><w:r><w:t>2</w:t></w:r></w:fldSimple>'
        reset = '<w:fldSimple w:instr=" SEQ Table \\r 3 \\h \\* ARABIC "><w:r><w:t>3</w:t></w:r></w:fldSimple>'
        body = ("<w:p>" + run("Figure ") + complex_field(shown, run("1")) + "</w:p>"
                "<w:p>" + run("Figure ") + locked_field(locked, run("ii")) + "</w:p>"
                "<w:p>" + run("Table ") + simple + "</w:p><w:p>" + run("Table ") + reset + "</w:p>")
        prose, meta = self.extract(body)
        # Shown, it is renumbered like any SEQ field, unless locked or reset.
        self.assertEqual(prose, "Figure [SEQ]\n\nFigure ii\n\nTable [SEQ]\n\nTable 3\n")
        self.assertIn(SEQ_FIELD_NOTE, meta["warnings"])

    def test_a_quoted_switch_does_not_hide_or_reset(self) -> None:
        body = ("<w:p>" + complex_field(code(r' SEQ "My \h list" \* ARABIC '), run("1")) + "</w:p>"
                "<w:p>" + complex_field(code(r' SEQ Figure \* "\r 5" '), run("2")) + "</w:p>"
                "<w:p>" + complex_field(code(r' SEQ "Quoted \" \h" '), run("3")) + "</w:p>")
        prose, meta = self.extract(body)
        self.assertEqual(prose, "[SEQ]\n\n[SEQ]\n\n[SEQ]\n")
        self.assertIn(SEQ_FIELD_NOTE, meta["warnings"])

    def test_locked_and_reset_seq_fields_keep_their_saved_text(self) -> None:
        locked_simple = '<w:fldSimple w:instr=" SEQ Table " w:fldLock="true"><w:r><w:t>4</w:t></w:r></w:fldSimple>'
        body = (f'<w:p>{run("Figure ")}{locked_field(code(" SEQ Figure "), run("3"))}</w:p>'
                f'<w:p>{run("Table ")}{locked_simple}</w:p>'
                + "<w:p>" + run("Figure ") + complex_field(code(r" SEQ Figure \r 5 "), run("5")) + "</w:p>"
                f'<w:p>{run("Figure ")}<w:fldSimple w:instr=" SEQ Figure \\R5 "><w:r><w:t>5</w:t></w:r></w:fldSimple></w:p>'
                # Unlocked by an explicit false, so it is renumbered like any other.
                f'<w:p>{run("Figure ")}{locked_field(code(" SEQ Figure "), run("6"), lock="0")}</w:p>')
        prose, meta = self.extract(body)
        self.assertEqual(prose, "Figure 3\n\nTable 4\n\nFigure 5\n\nFigure 5\n\nFigure [SEQ]\n")
        self.assertIn(SEQ_FIELD_NOTE, meta["warnings"])

    def test_a_lock_does_not_change_other_volatile_fields(self) -> None:
        prose, meta = self.extract(f'<w:p>{run("Page ")}{locked_field(code(" PAGE "), run("2"))}</w:p>')
        self.assertEqual(prose, "Page [PAGE]\n")
        self.assertNotIn(SEQ_FIELD_NOTE, meta["warnings"])

    def test_a_seq_nested_in_a_code_shows_nothing(self) -> None:
        simple = '<w:fldSimple w:instr=" SEQ Figure "><w:r><w:t>1</w:t></w:r></w:fldSimple>'
        nested = complex_field(code(" IF ") + complex_field(code(" SEQ Figure \\c "), run("2")) + code(' > 1 "many" "one" '),
                               run("many"))
        simple_nested = complex_field(code(" IF ") + simple + code(' > 2 "a" "b" '), run("b"))
        prose, meta = self.extract(f'<w:p>{run("Figures: ")}{nested}</w:p><w:p>{simple_nested}</w:p>')
        self.assertEqual(prose, "Figures: many\n\nb\n")
        self.assertNotIn(SEQ_FIELD_NOTE, meta["warnings"])

    def test_comment_anchors_comment_text_and_tracked_changes_use_the_token(self) -> None:
        from pilcrow.extract import extract

        def body(number: str) -> str:
            seq = complex_field(code(" SEQ Figure "), run(number))
            inserted = f'<w:ins w:id="5" w:author="Ada">{run("Figure ")}{seq}</w:ins>'
            simple = (f'<w:ins w:id="6" w:author="Ben"><w:fldSimple w:instr=" SEQ Table "><w:r><w:t>{number}</w:t>'
                      '</w:r></w:fldSimple></w:ins>')
            deleted_field = ('<w:del w:id="7" w:author="Cy"><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                             '<w:r><w:delInstrText xml:space="preserve"> SEQ Figure </w:delInstrText></w:r>'
                             f'<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:delText>{number}</w:delText></w:r>'
                             '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:del>')
            # A renumbered result tracked as a change inside the field's result.
            refreshed = complex_field(code(" SEQ Figure "), deleted("1", "Dee")
                                      + f'<w:ins w:id="8" w:author="Dee">{run(number)}</w:ins>')
            return (f'<w:p>{start("1")}{run("See Figure ")}{seq}{end("1")}</w:p><w:p>{inserted}</w:p>'
                    f'<w:p>{run("Table ")}{simple}</w:p><w:p>{run("Old ")}{deleted_field}{run("gone")}</w:p>'
                    f'<w:p>{run("Figure ")}{refreshed}</w:p>')

        comments = (f'<w:comments xmlns:w="{W}"><w:comment w:id="1" w:author="Ada"><w:p>{run("Compare Figure ")}'
                    f'{complex_field(code(" SEQ Figure "), run("9"))}</w:p></w:comment></w:comments>')
        extra = {"word/comments.xml": comments}
        prose, meta = self.extract(body("2"), extra=extra, relationships=COMMENTS_REL)
        self.assertEqual(prose, "See Figure [SEQ]\n\nFigure [SEQ]\n\nTable [SEQ]\n\nOld gone\n\nFigure [SEQ]\n")
        (comment,) = [entry for entry in meta["review"] if entry["kind"] == "comment"]
        self.assertEqual((comment["anchor"], comment["text"]), ("See Figure [SEQ]", "Compare Figure [SEQ]"))
        self.assertEqual([(entry["kind"], entry["text"]) for entry in meta["review"] if entry["kind"] != "comment"],
                         [("ins", "Figure [SEQ]"), ("ins", "[SEQ]"), ("del", "[SEQ]"), ("del", ""), ("ins", "")])
        before = extract(self.path).outputs()
        make_docx(self.path, body("5"), extra=extra, relationships=COMMENTS_REL)
        self.assertEqual(extract(self.path).outputs(), before)

    def test_ref_and_noteref_keep_their_saved_text(self) -> None:
        ref, noteref = code(r" REF _Ref9 \h "), code(r" NOTEREF _Ref2 \h ")
        body = (f'<w:p>{run("As ")}{complex_field(ref, run("Figure 3"))}{run(" shows.")}</w:p>'
                f'<w:p>{run("See note ")}{complex_field(noteref, run("4"))}{run(".")}</w:p>'
                f'<w:p>{run("See ")}<w:fldSimple w:instr=" REF _Ref9 \\h "><w:r><w:t>Figure 3</w:t></w:r></w:fldSimple></w:p>')
        prose, meta = self.extract(body)
        self.assertEqual(prose, "As Figure 3 shows.\n\nSee note 4.\n\nSee Figure 3\n")
        self.assertNotIn(SEQ_FIELD_NOTE, meta["warnings"])
        self.assertNotIn(VOLATILE_FIELD_NOTE, meta["warnings"])

    def test_documents_with_only_volatile_fields_keep_their_companions(self) -> None:
        # Pinned from v0.1.11 (before #100): PAGE, DATE, NUMPAGES and PAGEREF only, so the
        # [PAGE] note and prose are unchanged.
        volatile_docx(self.path)
        self.assertEqual(extract_outputs(self.path), {
            ".prose.md": "435a4dcf42176543771cd998d61db314c23e30c24505075b642d7d8e860266b7",
            ".meta.json": "8eb3bd09da969fabb2aba669a5f415eea119b9d0de2acaa94adc1e2721b65095",
        })


class StylerefFieldTests(unittest.TestCase):
    """Chapter numbers from STYLEREF fields with a paragraph-number switch read as [STYLEREF] (#103),
    because Word renumbers them when a heading is inserted; a STYLEREF that shows a heading's text
    keeps its saved result."""

    OLD = [("Intro", ["Setup"]), ("Method", ["Design", "Flow"]), ("Results", ["Rate"])]

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-styleref-fields-")
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "thesis.docx"

    def extract(self, body: str, *, extra: dict[str, str] | None = None, relationships: str = "") -> tuple[str, dict[str, Any]]:
        from pilcrow.extract import extract

        make_docx(self.path, body, extra=extra, relationships=relationships)
        result = extract(self.path)
        return result.prose, result.metadata

    def test_the_reproduction_reads_as_tokens(self) -> None:
        from pilcrow.extract import extract

        chapter_docx(self.path, self.OLD)
        result = extract(self.path)
        self.assertEqual(result.prose, "# Intro\n\nFigure [STYLEREF]-[SEQ]: Setup.\n\n# Method\n\n"
                                       "Figure [STYLEREF]-[SEQ]: Design.\n\nFigure [STYLEREF]-[SEQ]: Flow.\n\n"
                                       "# Results\n\nFigure [STYLEREF]-[SEQ]: Rate.\n")
        self.assertIn(STYLEREF_FIELD_NOTE, result.metadata["warnings"])
        self.assertIn(SEQ_FIELD_NOTE, result.metadata["warnings"])
        self.assertNotIn(VOLATILE_FIELD_NOTE, result.metadata["warnings"])
        # Field metadata records instructions, not results, so it is what it was before #103.
        self.assertEqual(result.metadata["fields"],
                         [field_entry(r"STYLEREF 1 \s"), field_entry(r"SEQ Figure \* ARABIC \s 1")] * 4)

    def test_renumbered_chapters_leave_companions_byte_identical(self) -> None:
        from pilcrow.extract import extract

        chapter_docx(self.path, self.OLD)
        before = extract(self.path).outputs()
        for first in (2, 7):
            chapter_docx(self.path, self.OLD, first=first)
            self.assertEqual(extract(self.path).outputs(), before)

    def test_number_switches_read_as_the_token_in_any_case(self) -> None:
        instructions = [r" STYLEREF 1 \s ", r' STYLEREF "Heading 1" \n ', r" STYLEREF 1 \r ", r" STYLEREF 1 \w ",
                        r" STYLEREF 1 \w \t ", r" STYLEREF 1 \S ", r' styleref "heading 1" \N ', r" STYLEREF 1 \p \W ",
                        r" STYLEREF 1 \l \R "]
        quote = {'"': "&quot;"}
        body = "".join("<w:p>" + run("Ch. ") + complex_field(code(instruction), run("3")) + "</w:p>"
                       + "<w:p>" + run("Ch. ") + '<w:fldSimple w:instr="' + escape(instruction, quote) + '">'
                       + "<w:r><w:t>3</w:t></w:r></w:fldSimple></w:p>" for instruction in instructions)
        prose, meta = self.extract(body)
        self.assertEqual(prose, "\n\n".join(["Ch. [STYLEREF]"] * 2 * len(instructions)) + "\n")
        self.assertIn(STYLEREF_FIELD_NOTE, meta["warnings"])
        self.assertNotIn(VOLATILE_FIELD_NOTE, meta["warnings"])
        self.assertEqual([field["command"] for field in meta["fields"]][:2], ["STYLEREF", "STYLEREF"])

    def test_heading_text_quoted_and_locked_styleref_fields_keep_their_saved_text(self) -> None:
        cases = [(r" STYLEREF 1 ", "Introduction"), (r" STYLEREF 1 \p ", "above"), (r" STYLEREF 1 \l ", "Results"),
                 (r" STYLEREF 1 \t ", "Method"), (r' STYLEREF "Heading \n 1" ', "Intro"),
                 (r' STYLEREF "Quoted \" \s" ', "Setup"), (r" STYLEREF 1 \* MERGEFORMAT ", "Rate")]
        body = "".join("<w:p>" + run("See ") + complex_field(code(instruction), run(result)) + "</w:p>"
                       for instruction, result in cases)
        locked_simple = '<w:fldSimple w:instr=" STYLEREF 1 \\s " w:fldLock="true"><w:r><w:t>2</w:t></w:r></w:fldSimple>'
        locked, unlocked = code(r" STYLEREF 1 \s "), code(r" STYLEREF 1 \n ")
        body += (f'<w:p>{run("Ch. ")}{locked_field(locked, run("4"))}</w:p>'
                 f'<w:p>{run("Ch. ")}{locked_simple}</w:p>'
                 f'<w:p>{run("See ")}<w:fldSimple w:instr=" STYLEREF 1 "><w:r><w:t>Intro</w:t></w:r></w:fldSimple></w:p>'
                 # Unlocked by an explicit false, so it is renumbered like any other.
                 f'<w:p>{run("Ch. ")}{locked_field(unlocked, run("5"), lock="0")}</w:p>')
        prose, meta = self.extract(body)
        self.assertEqual(prose, "See Introduction\n\nSee above\n\nSee Results\n\nSee Method\n\nSee Intro\n\n"
                                "See Setup\n\nSee Rate\n\nCh. 4\n\nCh. 2\n\nSee Intro\n\nCh. [STYLEREF]\n")

    def test_saved_text_styleref_fields_add_no_note(self) -> None:
        locked_simple = '<w:fldSimple w:instr=" STYLEREF 1 \\s " w:fldLock="1"><w:r><w:t>2</w:t></w:r></w:fldSimple>'
        body = ("<w:p>" + complex_field(code(" STYLEREF 1 "), run("Intro")) + "</w:p>"
                "<w:p>" + complex_field(code(r" STYLEREF 1 \p "), run("above")) + "</w:p>"
                "<w:p>" + complex_field(code(r' STYLEREF "x \s" '), run("x")) + "</w:p>"
                "<w:p>" + locked_field(code(r" STYLEREF 1 \s "), run("4")) + locked_simple + "</w:p>")
        _, meta = self.extract(body)
        self.assertNotIn(STYLEREF_FIELD_NOTE, meta["warnings"])
        self.assertNotIn(VOLATILE_FIELD_NOTE, meta["warnings"])

    def test_a_styleref_nested_in_a_code_or_a_hidden_result_shows_nothing(self) -> None:
        simple = '<w:fldSimple w:instr=" STYLEREF 1 \\s "><w:r><w:t>1</w:t></w:r></w:fldSimple>'
        nested = complex_field(code(" IF ") + complex_field(code(r" STYLEREF 1 \s "), run("2")) + code(' > 1 "late" "early" '),
                               run("late"))
        simple_nested = complex_field(code(" IF ") + simple + code(' > 2 "a" "b" '), run("b"))
        # A field in a volatile field's result is hidden behind that field's token.
        in_date = complex_field(code(" DATE "), run("Chapter ") + complex_field(code(r" STYLEREF 1 \s "), run("3")))
        in_hidden_seq = complex_field(code(r" SEQ Chapter \h "), complex_field(code(r" STYLEREF 1 \n "), run("3")))
        prose, meta = self.extract(f'<w:p>{run("Chapter: ")}{nested}</w:p><w:p>{simple_nested}</w:p>'
                                   f'<w:p>{run("On ")}{in_date}</w:p><w:p>{run("Next")}{in_hidden_seq}</w:p>')
        self.assertEqual(prose, "Chapter: late\n\nb\n\nOn [DATE]\n\nNext\n")
        self.assertNotIn(STYLEREF_FIELD_NOTE, meta["warnings"])
        # Each nested field's code is still recorded (a complex field when it ends).
        self.assertEqual([field["command"] for field in meta["fields"]],
                         ["STYLEREF", "IF", "STYLEREF", "IF", "STYLEREF", "DATE", "STYLEREF", "SEQ"])

    def test_comment_anchors_comment_text_and_tracked_changes_use_the_token(self) -> None:
        from pilcrow.extract import extract

        def body(number: str) -> str:
            styleref = complex_field(code(r" STYLEREF 1 \s "), run(number))
            inserted = f'<w:ins w:id="5" w:author="Ada">{run("Chapter ")}{styleref}</w:ins>'
            simple = (f'<w:ins w:id="6" w:author="Ben"><w:fldSimple w:instr=" STYLEREF 1 \\n "><w:r><w:t>{number}</w:t>'
                      '</w:r></w:fldSimple></w:ins>')
            deleted_field = ('<w:del w:id="7" w:author="Cy"><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                             '<w:r><w:delInstrText xml:space="preserve"> STYLEREF 1 \\s </w:delInstrText></w:r>'
                             f'<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:delText>{number}</w:delText></w:r>'
                             '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:del>')
            # A renumbered result tracked as a change inside the field's result.
            refreshed = complex_field(code(r" STYLEREF 1 \s "), deleted("1", "Dee")
                                      + f'<w:ins w:id="8" w:author="Dee">{run(number)}</w:ins>')
            return (f'<w:p>{start("1")}{run("See Ch. ")}{styleref}{end("1")}</w:p><w:p>{inserted}</w:p>'
                    f'<w:p>{run("Ch. ")}{simple}</w:p><w:p>{run("Old ")}{deleted_field}{run("gone")}</w:p>'
                    f'<w:p>{run("Chapter ")}{refreshed}</w:p>')

        commented = complex_field(code(r" STYLEREF 1 \w "), run("9"))
        comments = (f'<w:comments xmlns:w="{W}"><w:comment w:id="1" w:author="Ada"><w:p>{run("Compare Ch. ")}'
                    f'{commented}</w:p></w:comment></w:comments>')
        extra = {"word/comments.xml": comments}
        prose, meta = self.extract(body("2"), extra=extra, relationships=COMMENTS_REL)
        self.assertEqual(prose, "See Ch. [STYLEREF]\n\nChapter [STYLEREF]\n\nCh. [STYLEREF]\n\nOld gone\n\n"
                                "Chapter [STYLEREF]\n")
        (comment,) = [entry for entry in meta["review"] if entry["kind"] == "comment"]
        self.assertEqual((comment["anchor"], comment["text"]), ("See Ch. [STYLEREF]", "Compare Ch. [STYLEREF]"))
        self.assertEqual([(entry["kind"], entry["text"]) for entry in meta["review"] if entry["kind"] != "comment"],
                         [("ins", "Chapter [STYLEREF]"), ("ins", "[STYLEREF]"), ("del", "[STYLEREF]"), ("del", ""),
                          ("ins", "")])
        before = extract(self.path).outputs()
        make_docx(self.path, body("5"), extra=extra, relationships=COMMENTS_REL)
        self.assertEqual(extract(self.path).outputs(), before)

    def test_documents_without_a_numbered_styleref_keep_their_companions(self) -> None:
        # Pinned from the stack before #103: STYLEREF fields that show a heading's text, \p, \l
        # and \t alone, a quoted switch, locked number switches (complex and w:fldSimple), and
        # SEQ captions, under numbered headings.
        locked_simple = '<w:fldSimple w:instr=" STYLEREF 1 \\s " w:fldLock="true"><w:r><w:t>2</w:t></w:r></w:fldSimple>'
        body = (paragraph("Intro", '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>')
                + "<w:p>" + run("See ") + complex_field(code(" STYLEREF 1 "), run("Intro")) + run(", ")
                + complex_field(code(r" STYLEREF 1 \p "), run("above")) + run(", ")
                + complex_field(code(r" STYLEREF 1 \l \t "), run("Intro")) + run(" and ")
                + complex_field(code(r' STYLEREF "Heading \n 1" '), run("Intro")) + run(".") + "</w:p>"
                + "<w:p>" + run("Figure ") + locked_field(code(r" STYLEREF 1 \s "), run("1")) + run("-")
                + complex_field(code(r" SEQ Figure \* ARABIC \s 1 "), run("1")) + run(": Setup.") + "</w:p>"
                + "<w:p>" + run("Table ") + locked_simple + run("-")
                + complex_field(code(r" SEQ Table \* ARABIC \s 1 "), run("1")) + run(": Data.") + "</w:p>")
        make_docx(self.path, body, extra={"word/styles.xml": CHAPTER_STYLES, "word/numbering.xml": CHAPTER_NUMBERING},
                  relationships=(f'<Relationship Id="styles" Type="{R}/styles" Target="styles.xml"/>'
                                 f'<Relationship Id="numbering" Type="{R}/numbering" Target="numbering.xml"/>'))
        self.assertEqual(extract_outputs(self.path), {
            ".prose.md": "298c8b2665ed46365f442cb788110982fbcaec69ff00669e86cca0cdf8b9476b",
            ".meta.json": "7e49eb460707c42deaec42763ea0e87196eec6c7b80ffb3cb2cbf4250daf8113",
        })

    def test_seq_only_documents_keep_their_companions(self) -> None:
        # Pinned from the stack before #103 (after #100), so a SEQ-only document's prose and
        # warnings are unchanged.
        caption_docx(self.path, ["Setup", "Method", "Results"])
        self.assertEqual(extract_outputs(self.path), {
            ".prose.md": "73555f1590c4de5e645de60f6525eef8e33b57a69dfca30af4e791eab862dca1",
            ".meta.json": "f5533b56bc952aba668a31b959358226568f0dd929c5335c836e6a8094e3b530",
        })


def saved_number_body() -> str:
    """LISTNUM and AUTONUM fields that keep their saved number (#109): LISTNUM with a \\s start-at
    switch (complex and w:fldSimple, any case), and locked LISTNUM and AUTONUM fields."""
    locked_simple = '<w:fldSimple w:instr=" AUTONUMLGL " w:fldLock="true"><w:r><w:t>4.</w:t></w:r></w:fldSimple>'
    return ("<w:p>" + complex_field(code(r" LISTNUM NumberDefault \l 1 \s 5 "), run("5)")) + run(" The term is one year.") + "</w:p>"
            + "<w:p>" + run("Art. ") + '<w:fldSimple w:instr=" LISTNUM LegalDefault \\S6 "><w:r><w:t>6.</w:t></w:r></w:fldSimple>'
            + run(" Notices go by post.") + "</w:p>"
            + "<w:p>" + locked_field(code(" LISTNUM "), run("2)")) + run(" Fees apply.") + "</w:p>"
            + "<w:p>" + locked_field(code(r" AUTONUM \s : "), run("3:")) + run(" English law applies.") + "</w:p>"
            + "<w:p>" + locked_simple + run(" Disputes go to arbitration.") + "</w:p>")


class ListnumFieldTests(unittest.TestCase):
    """Automatic paragraph numbers from LISTNUM and AUTONUM fields read as [LISTNUM], [AUTONUM], …
    (#109), because Word renumbers them when a paragraph is inserted; a LISTNUM with a \\s start-at
    switch and a locked field keep their saved result."""

    OLD = ["The tenant pays rent monthly.", "The landlord repairs the roof.", "Notices go by post.",
           "English law applies."]

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-listnum-fields-")
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "lease.docx"

    def extract(self, body: str, *, extra: dict[str, str] | None = None, relationships: str = "") -> tuple[str, dict[str, Any]]:
        from pilcrow.extract import extract

        make_docx(self.path, body, extra=extra, relationships=relationships)
        result = extract(self.path)
        return result.prose, result.metadata

    def test_the_reproduction_reads_as_tokens(self) -> None:
        from pilcrow.extract import extract

        cases = [(LISTNUM_CLAUSE, ")", "[LISTNUM]", r"LISTNUM NumberDefault \l 1"), (" AUTONUM ", ".", "[AUTONUM]", "AUTONUM"),
                 (" AUTONUMLGL ", ".", "[AUTONUMLGL]", "AUTONUMLGL"), (" AUTONUMOUT ", ".", "[AUTONUMOUT]", "AUTONUMOUT")]
        for instruction, suffix, token, recorded in cases:
            with self.subTest(instruction):
                clause_docx(self.path, self.OLD, instruction=instruction, suffix=suffix)
                result = extract(self.path)
                self.assertEqual(result.prose, "".join(f"{token} {clause}\n\n" for clause in self.OLD)[:-1])
                self.assertEqual(result.metadata["warnings"].count(LISTNUM_FIELD_NOTE), 1)
                self.assertNotIn(VOLATILE_FIELD_NOTE, result.metadata["warnings"])
                # Field metadata records instructions, not results, so it is what it was before #109.
                self.assertEqual(result.metadata["fields"], [field_entry(recorded)] * 4)

    def test_renumbered_clauses_leave_companions_byte_identical(self) -> None:
        from pilcrow.extract import extract

        for instruction, suffix in ((LISTNUM_CLAUSE, ")"), (" AUTONUM ", "."), (r" LISTNUM LegalDefault ", ".")):
            with self.subTest(instruction):
                clause_docx(self.path, self.OLD, instruction=instruction, suffix=suffix, label="Clause ")
                before = extract(self.path).outputs()
                for first in (2, 9):
                    clause_docx(self.path, self.OLD, instruction=instruction, suffix=suffix, label="Clause ", first=first)
                    self.assertEqual(extract(self.path).outputs(), before)

    def test_switches_that_do_not_fix_the_number_read_as_the_token(self) -> None:
        instructions = [(" LISTNUM ", "[LISTNUM]"), (r" LISTNUM LegalDefault \l 2 ", "[LISTNUM]"),
                        (r' LISTNUM "My \s list" ', "[LISTNUM]"), (r' listnum NumberDefault \l "\s 3" ', "[LISTNUM]"),
                        (r" LISTNUM \* MERGEFORMAT ", "[LISTNUM]"), (r" AUTONUM \s . ", "[AUTONUM]"),
                        (r" AUTONUM \e ", "[AUTONUM]"), (r" autonumlgl \e \s : ", "[AUTONUMLGL]"),
                        (r" AutoNumOut \s 5 ", "[AUTONUMOUT]")]
        quote = {'"': "&quot;"}
        body = "".join("<w:p>" + run("Art. ") + complex_field(code(instruction), run("3.")) + "</w:p>"
                       + "<w:p>" + run("Art. ") + '<w:fldSimple w:instr="' + escape(instruction, quote) + '">'
                       + "<w:r><w:t>3.</w:t></w:r></w:fldSimple></w:p>" for instruction, _ in instructions)
        prose, meta = self.extract(body)
        self.assertEqual(prose, "\n\n".join(f"Art. {token}" for _, token in instructions for _ in range(2)) + "\n")
        self.assertEqual(meta["warnings"].count(LISTNUM_FIELD_NOTE), 1)
        self.assertNotIn(VOLATILE_FIELD_NOTE, meta["warnings"])
        self.assertEqual([field["command"] for field in meta["fields"]][:2], ["LISTNUM", "LISTNUM"])

    def test_a_start_at_switch_and_a_locked_field_keep_the_saved_text(self) -> None:
        body = saved_number_body() + ("<w:p>" + locked_field(code(" AUTONUM "), run("7."), lock="0")
                                      + run(" Unlocked by an explicit false.") + "</w:p>")
        prose, meta = self.extract(body)
        self.assertEqual(prose, "5) The term is one year.\n\nArt. 6.\nNotices go by post.\n\n2) Fees apply.\n\n"
                                "3: English law applies.\n\n4. Disputes go to arbitration.\n\n"
                                "[AUTONUM] Unlocked by an explicit false.\n")
        self.assertIn(LISTNUM_FIELD_NOTE, meta["warnings"])

    def test_saved_text_fields_add_no_note(self) -> None:
        _, meta = self.extract(saved_number_body())
        self.assertNotIn(LISTNUM_FIELD_NOTE, meta["warnings"])
        self.assertNotIn(VOLATILE_FIELD_NOTE, meta["warnings"])

    def test_a_listnum_nested_in_a_code_or_a_hidden_result_shows_nothing(self) -> None:
        simple = '<w:fldSimple w:instr=" AUTONUM "><w:r><w:t>1.</w:t></w:r></w:fldSimple>'
        nested = complex_field(code(" IF ") + complex_field(code(" LISTNUM "), run("2)")) + code(' = "2)" "two" "other" '),
                               run("two"))
        simple_nested = complex_field(code(" IF ") + simple + code(' = "1." "a" "b" '), run("a"))
        in_date = complex_field(code(" DATE "), run("Clause ") + complex_field(code(" LISTNUM "), run("3)")))
        prose, meta = self.extract(f'<w:p>{run("Clause: ")}{nested}</w:p><w:p>{simple_nested}</w:p>'
                                   f'<w:p>{run("On ")}{in_date}</w:p>')
        self.assertEqual(prose, "Clause: two\n\na\n\nOn [DATE]\n")
        self.assertNotIn(LISTNUM_FIELD_NOTE, meta["warnings"])
        self.assertEqual([field["command"] for field in meta["fields"]],
                         ["LISTNUM", "IF", "AUTONUM", "IF", "LISTNUM", "DATE"])

    def test_comment_anchors_comment_text_and_tracked_changes_use_the_token(self) -> None:
        from pilcrow.extract import extract

        def body(number: str) -> str:
            listnum = complex_field(code(LISTNUM_CLAUSE), run(f"{number})"))
            inserted = f'<w:ins w:id="5" w:author="Ada">{run("Clause ")}{listnum}</w:ins>'
            simple = (f'<w:ins w:id="6" w:author="Ben"><w:fldSimple w:instr=" AUTONUM "><w:r><w:t>{number}.</w:t>'
                      '</w:r></w:fldSimple></w:ins>')
            deleted_field = ('<w:del w:id="7" w:author="Cy"><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                             '<w:r><w:delInstrText xml:space="preserve"> AUTONUMLGL </w:delInstrText></w:r>'
                             f'<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:delText>{number}.</w:delText></w:r>'
                             '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:del>')
            # A renumbered result tracked as a change inside the field's result.
            refreshed = complex_field(code(" LISTNUM "), deleted("1)", "Dee")
                                      + f'<w:ins w:id="8" w:author="Dee">{run(number + ")")}</w:ins>')
            return (f'<w:p>{start("1")}{run("See Art. ")}{listnum}{end("1")}</w:p><w:p>{inserted}</w:p>'
                    f'<w:p>{run("Art. ")}{simple}</w:p><w:p>{run("Old ")}{deleted_field}{run("gone")}</w:p>'
                    f'<w:p>{run("Clause ")}{refreshed}</w:p>')

        commented = complex_field(code(" AUTONUMOUT "), run("9."))
        comments = (f'<w:comments xmlns:w="{W}"><w:comment w:id="1" w:author="Ada"><w:p>{run("Compare Art. ")}'
                    f'{commented}</w:p></w:comment></w:comments>')
        extra = {"word/comments.xml": comments}
        prose, meta = self.extract(body("2"), extra=extra, relationships=COMMENTS_REL)
        self.assertEqual(prose, "See Art. [LISTNUM]\n\nClause [LISTNUM]\n\nArt. [AUTONUM]\n\nOld gone\n\n"
                                "Clause [LISTNUM]\n")
        (comment,) = [entry for entry in meta["review"] if entry["kind"] == "comment"]
        self.assertEqual((comment["anchor"], comment["text"]), ("See Art. [LISTNUM]", "Compare Art. [AUTONUMOUT]"))
        self.assertEqual([(entry["kind"], entry["text"]) for entry in meta["review"] if entry["kind"] != "comment"],
                         [("ins", "Clause [LISTNUM]"), ("ins", "[AUTONUM]"), ("del", "[AUTONUMLGL]"), ("del", ""),
                          ("ins", "")])
        self.assertEqual(meta["warnings"].count(LISTNUM_FIELD_NOTE), 1)
        before = extract(self.path).outputs()
        make_docx(self.path, body("5"), extra=extra, relationships=COMMENTS_REL)
        self.assertEqual(extract(self.path).outputs(), before)

    def test_a_token_in_a_comment_alone_reads_as_the_token(self) -> None:
        comments = (f'<w:comments xmlns:w="{W}"><w:comment w:id="1" w:author="Ada"><w:p>{run("See ")}'
                    f'{complex_field(code(" LISTNUM "), run("3)"))}</w:p></w:comment></w:comments>')
        _, meta = self.extract(f'<w:p>{start("1")}{run("Rent.")}{end("1")}</w:p>',
                               extra={"word/comments.xml": comments}, relationships=COMMENTS_REL)
        (comment,) = [entry for entry in meta["review"] if entry["kind"] == "comment"]
        self.assertEqual(comment["text"], "See [LISTNUM]")

    def test_documents_whose_numbers_keep_their_saved_text_keep_their_companions(self) -> None:
        # Pinned from the stack before #109: a \s start-at LISTNUM and locked LISTNUM/AUTONUM fields.
        make_docx(self.path, saved_number_body())
        self.assertEqual(extract_outputs(self.path), {
            ".prose.md": "dc9b36da1ca46ef7f5cd912676ed78c6aa851dccbc68f32b44b210b2080b3d90",
            ".meta.json": "4c46cd48585af504fac1bedc0bbe327fc177d35548463672a25dc33abdf639f0",
        })

def unnumbered_body() -> str:
    """Prose with no typed paragraph number at a line start (#107): numbers mid-line, years,
    single-letter labels, ")"-labels, Word list numbering and a table, around ordinary sentences."""
    cell = '<w:tbl><w:tr><w:tc>' + paragraph("Left cell. 3 items.") + '</w:tc><w:tc>' + paragraph("A. Right cell.") + '</w:tc></w:tr></w:tbl>'
    return (paragraph("Introduction", '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>')
            + paragraph("We had 3. Then more came. Step 1. Open the file.")
            + paragraph("2020. It was a good year. See Art. 5 of the Act and ch. 4.")
            + paragraph("A. General terms apply. I. Scope is narrow.")
            + paragraph("1) First option. (a) Second option.")
            + paragraph("MD. The doctor arrived. 1234. A long number.")
            + list_item("First item. It has two sentences.", "1") + list_item("Second item.", "1")
            + cell)


def unnumbered_docx(path: Path) -> None:
    make_docx(path, unnumbered_body(),
              extra={"word/numbering.xml": numbering(abstract_num("0", level(0, fmt="decimal", text="%1.")),
                                                     num("1", "0"))},
              relationships=NUMBERING_REL)


class TypedParagraphNumberTests(unittest.TestCase):
    """A paragraph number typed at the start of a line stays on the line with its text (#107)."""

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-typed-numbers-")
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "contract.docx"

    def prose(self, body: str) -> str:
        from pilcrow.extract import extract

        make_docx(self.path, body)
        return extract(self.path).prose

    def test_typed_numbers_stay_with_their_text(self) -> None:
        cell = '<w:tbl><w:tr><w:tc>' + paragraph("IV. Results. They hold.") + '</w:tc></w:tr></w:tbl>'
        body = (paragraph("12. The Customer shall pay. Late fees apply.") + paragraph("2.3. Methods and data")
                + paragraph("xii. The term") + paragraph("(1. First clause.") + cell)
        self.assertEqual(self.prose(body), "12. The Customer shall pay.\nLate fees apply.\n\n2.3. Methods and data\n\n"
                                           "xii. The term\n\n(1. First clause.\n\n[Table]\n\n[Row]\n\n[Cell]\n\n"
                                           "IV. Results.\nThey hold.\n\n[/Row]\n\n[/Table]\n")

    def test_a_typed_number_after_a_line_break_stays_with_its_text(self) -> None:
        body = "<w:p>" + run("Recitals.") + "<w:r><w:br/></w:r>" + run("2. The parties agree.") + "</w:p>"
        self.assertEqual(self.prose(body), "Recitals.\n2. The parties agree.\n")

    def test_an_autonum_result_stays_with_its_text(self) -> None:
        # A locked AUTONUM keeps its saved "1." (an unlocked one reads [AUTONUM] since #109).
        autonum = locked_field(code(" AUTONUM "), run("1."))
        simple = '<w:fldSimple w:instr=" AUTONUM " w:fldLock="1"><w:r><w:t>2.</w:t></w:r></w:fldSimple>'
        body = (f"<w:p>{autonum}{run(' The term is one year.')}</w:p>"
                f"<w:p>{simple}{run(' Notices go by post. They are in writing.')}</w:p>")
        self.assertEqual(self.prose(body), "1. The term is one year.\n\n2. Notices go by post.\nThey are in writing.\n")

    def test_an_automatic_number_token_stays_with_its_text(self) -> None:
        # Issue #109: an unlocked LISTNUM or AUTONUM reads as its token, on the line with its clause.
        body = "".join(f"<w:p>{complex_field(code(instruction), run(result))}{run(' The term is one year. It renews.')}</w:p>"
                       for instruction, result in ((" AUTONUM ", "1."), (LISTNUM_CLAUSE, "2)"), (" AUTONUMLGL ", "3.")))
        self.assertEqual(self.prose(body), "[AUTONUM] The term is one year.\nIt renews.\n\n"
                                           "[LISTNUM] The term is one year.\nIt renews.\n\n"
                                           "[AUTONUMLGL] The term is one year.\nIt renews.\n")

    def test_documents_without_a_leading_number_label_keep_their_companions(self) -> None:
        # Pinned from the stack before #107. Re-pinned when numbered list items read "1." (#113):
        # the two decimal list items moved; metadata did not.
        unnumbered_docx(self.path)
        self.assertEqual(extract_outputs(self.path), {
            ".prose.md": "42d3c4c8f17c00bbb0e562340c00f433305d09b9a93cc4582fa2b2de37ef8976",
            ".meta.json": "8ebd2a9abe86ad06b4fa135e8f01247c14e87d2d0e8ce456f399778fcff0e6ed",
        })
        caption_docx(self.path, ["Setup", "Method", "Results"])
        self.assertEqual(extract_outputs(self.path), {
            ".prose.md": "73555f1590c4de5e645de60f6525eef8e33b57a69dfca30af4e791eab862dca1",
            ".meta.json": "f5533b56bc952aba668a31b959358226568f0dd929c5335c836e6a8094e3b530",
        })


def custom_level(pattern: str, text: str = "%1.") -> str:
    """A level with a custom number format, as Word writes it: in mc:Choice, with a decimal Fallback."""
    return (f'<w:lvl w:ilvl="0"><w:start w:val="1"/><mc:AlternateContent xmlns:mc="{MC}">'
            f'<mc:Choice Requires="w14"><w:numFmt w:val="custom" w:format="{pattern}"/></mc:Choice>'
            f'<mc:Fallback><w:numFmt w:val="decimal"/></mc:Fallback></mc:AlternateContent>'
            f'<w:lvlText w:val="{text}"/></w:lvl>')


STYLES_REL = f'<Relationship Id="styles" Type="{R}/styles" Target="styles.xml"/>'
FOOTNOTES_REL = f'<Relationship Id="footnotes" Type="{R}/footnotes" Target="footnotes.xml"/>'


class ListMarkerTests(unittest.TestCase):
    """A list item's prose marker shows its kind: "1." for a numbered level, "-" for anything else (#113)."""

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-list-markers-")
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "list.docx"

    def prose(self, body: str, numbering_xml: str | None, *, extra: dict[str, str] | None = None,
              relationships: str = "") -> str:
        from pilcrow.extract import extract

        parts = dict(extra or {})
        if numbering_xml is not None:
            parts["word/numbering.xml"] = numbering_xml
            relationships += NUMBERING_REL
        make_docx(self.path, body, extra=parts, relationships=relationships)
        return extract(self.path).prose

    def test_numbered_formats_read_one(self) -> None:
        cases = {
            "decimal": level(0, "decimal", "%1."),
            "lowerLetter": level(0, "lowerLetter", "%1)"),
            "upperRoman": level(0, "upperRoman", "(%1)"),
            "decimalZero": level(0, "decimalZero", "%1."),
            "custom 001": custom_level("001, 002, 003, ..."),
            "absent numFmt": '<w:lvl w:ilvl="0"><w:lvlText w:val="%1."/></w:lvl>',
            "multi-level text": level(0, "decimal", "Article %1"),
        }
        for name, definition in cases.items():
            with self.subTest(name):
                self.assertEqual(self.prose(list_item("Item.", "1"), numbering(abstract_num("0", definition), num("1", "0"))),
                                 "1. Item.\n")

    def test_bullets_and_unnumbered_levels_read_dash(self) -> None:
        cases = {
            "bullet": level(0, "bullet", "•"),
            "bullet with placeholder": level(0, "bullet", "%1"),
            "none": level(0, "none", "%1."),
            "placeholder-free text": level(0, "decimal", "Note:"),
            "empty text": level(0, "decimal", ""),
            "no lvlText": '<w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/></w:lvl>',
        }
        for name, definition in cases.items():
            with self.subTest(name):
                self.assertEqual(self.prose(list_item("Item.", "1"), numbering(abstract_num("0", definition), num("1", "0"))),
                                 "- Item.\n")

    def test_unknown_levels_read_dash(self) -> None:
        numbered = numbering(abstract_num("0", level(0, "decimal", "%1.")), num("1", "0"))
        cases = {
            "no numbering part": (list_item("Item.", "1"), None),
            "unknown numId": (list_item("Item.", "8"), numbered),
            "unknown abstractNum": (list_item("Item.", "1"),
                                    numbering(abstract_num("0", level(0, "decimal", "%1.")), num("1", "6"))),
            "unknown level": (list_item("Item.", "1", ilvl=3), numbered),
            "numStyleLink": (list_item("Item.", "1"), numbering(
                '<w:abstractNum w:abstractNumId="0"><w:numStyleLink w:val="Steps"/></w:abstractNum>', num("1", "0"))),
        }
        for name, (body, numbering_xml) in cases.items():
            with self.subTest(name):
                indent = "      " if name == "unknown level" else ""
                self.assertEqual(self.prose(body, numbering_xml), indent + "- Item.\n")

    def test_level_override_changes_the_marker(self) -> None:
        abstract = abstract_num("0", level(0, "bullet", "•"))
        override = f'<w:lvlOverride w:ilvl="0">{level(0, "decimal", "%1.")}</w:lvlOverride>'
        body = list_item("Plain.", "1") + list_item("Overridden.", "2")
        self.assertEqual(self.prose(body, numbering(abstract, num("1", "0"), num("2", "0", override))),
                         "- Plain.\n\n1. Overridden.\n")
        # A start override alone keeps the abstract level's format.
        start = '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="4"/></w:lvlOverride>'
        self.assertEqual(self.prose(list_item("Item.", "1"), numbering(abstract, num("1", "0", start))), "- Item.\n")

    def test_style_inherited_numbering(self) -> None:
        styles = (f'<w:styles xmlns:w="{W}"><w:style w:type="paragraph" w:styleId="Step">'
                  '<w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>'
                  '<w:style w:type="paragraph" w:styleId="NoList">'
                  '<w:pPr><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr></w:style></w:styles>')
        body = (paragraph("Styled step.", '<w:pPr><w:pStyle w:val="Step"/></w:pPr>')
                + paragraph("Inherited numId.", '<w:pPr><w:pStyle w:val="Step"/><w:numPr><w:ilvl w:val="1"/></w:numPr></w:pPr>')
                # Own numPr with only ilvl while the style switches numbering off: a "-" item, as before.
                + paragraph("Switched off.", '<w:pPr><w:pStyle w:val="NoList"/><w:numPr><w:ilvl w:val="0"/></w:numPr></w:pPr>'))
        numbering_xml = numbering(abstract_num("0", level(0, "decimal", "%1."), level(1, "lowerLetter", "%2)")),
                                  num("1", "0"))
        self.assertEqual(self.prose(body, numbering_xml, extra={"word/styles.xml": styles}, relationships=STYLES_REL),
                         "1. Styled step.\n\n  1. Inherited numId.\n\n- Switched off.\n")

    def test_nested_lists_keep_their_indentation(self) -> None:
        numbering_xml = numbering(abstract_num("0", level(0), level(1, "decimal", "%2.")),
                                  abstract_num("1", level(0, "decimal", "%1."), level(1)),
                                  num("1", "0"), num("2", "1"))
        body = (list_item("Bullet.", "1") + list_item("Numbered under a bullet.", "1", 1)
                + list_item("Numbered.", "2") + list_item("Bullet under a number.", "2", 1))
        self.assertEqual(self.prose(body, numbering_xml),
                         "- Bullet.\n\n  1. Numbered under a bullet.\n\n1. Numbered.\n\n  - Bullet under a number.\n")

    def test_continuation_lines_align_under_the_text(self) -> None:
        numbering_xml = numbering(abstract_num("0", level(0, "decimal", "%1."), level(1, "decimal", "%2.")),
                                  abstract_num("1", level(0)), num("1", "0"), num("2", "1"))
        body = (list_item("Open the file. Then sign it.", "1") + list_item("Check it. Send it.", "1", 1)
                + list_item("Pen. Paper.", "2"))
        self.assertEqual(self.prose(body, numbering_xml),
                         "1. Open the file.\n   Then sign it.\n\n  1. Check it.\n     Send it.\n\n- Pen.\n  Paper.\n")

    def test_numbered_items_in_a_table_cell_and_a_footnote(self) -> None:
        footnotes = (f'<w:footnotes xmlns:w="{W}"><w:footnote w:id="1">{list_item("Noted step.", "1")}'
                     f'{list_item("Noted bullet.", "2")}</w:footnote></w:footnotes>')
        body = ("<w:tbl><w:tr><w:tc>" + list_item("Cell step.", "1") + list_item("Cell bullet.", "2")
                + "</w:tc><w:tc>" + paragraph("Plain.") + "</w:tc></w:tr></w:tbl>"
                + f'<w:p>{run("See note.")}<w:r><w:footnoteReference w:id="1"/></w:r></w:p>')
        prose = self.prose(body, numbering(abstract_num("0", level(0, "decimal", "%1.")), abstract_num("1", level(0)),
                                           num("1", "0"), num("2", "1")),
                           extra={"word/footnotes.xml": footnotes}, relationships=FOOTNOTES_REL)
        lines = prose.split("\n")
        for expected in ("1. Cell step.", "- Cell bullet.", "1. Noted step.", "- Noted bullet."):
            self.assertIn(expected, lines, prose)

    def test_inserting_a_numbered_item_adds_one_prose_line(self) -> None:
        def items(*texts: str) -> list[str]:
            return self.prose("".join(list_item(text, "1") for text in texts),
                              numbering(abstract_num("0", level(0, "decimal", "%1.")), num("1", "0"))).split("\n")

        old = items("Open the file.", "Sign it.", "Send it.")
        new = items("Read the terms.", "Open the file.", "Sign it.", "Send it.")
        self.assertEqual(new, ["1. Read the terms.", "", *old])

    def test_documents_with_only_bullets_or_no_lists_keep_their_companions(self) -> None:
        # Pinned from the stack before #113.
        body = (paragraph("Title", '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>')
                + paragraph("Supplies. Bring them.") + list_item("Pen. A blue one.", "1") + list_item("Ink.", "1", 1)
                + list_item("Placeholder-free.", "2") + list_item("Unknown.", "9")
                + "<w:tbl><w:tr><w:tc>" + list_item("Cell bullet.", "1") + "</w:tc><w:tc/></w:tr></w:tbl>")
        bullets = numbering(abstract_num("0", level(0), level(1, "bullet", "o")),
                            abstract_num("1", level(0, "decimal", "Note:")), num("1", "0"), num("2", "1"))
        make_docx(self.path, body, extra={"word/numbering.xml": bullets}, relationships=NUMBERING_REL)
        self.assertEqual(extract_outputs(self.path), {
            ".prose.md": "15d617709ed4b32c3f20f9fcb9ad6941f12e2813cbd8063c0cd129c8b1538295",
            ".meta.json": "a46aec1deb8c293133266726eb7f516835d977873bc7e7ab5a0b6aee189ee083",
        })
        unnumbered = (paragraph("Title", '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>')
                      + paragraph("1. A typed number. Then more.")
                      + "<w:tbl><w:tr><w:tc>" + paragraph("Cell.") + "</w:tc><w:tc/></w:tr></w:tbl>")
        make_docx(self.path, unnumbered)
        self.assertEqual(extract_outputs(self.path), {
            ".prose.md": "b122fd0d33b917af807493490a7313cded7e650ea282212f297c6d4aef51b80e",
            ".meta.json": "9f104b2b07af8d0e119cde3d507f6be7b113369550a77c4d60c5b70983ff4143",
        })


class NoteTests(unittest.TestCase):
    """Footnotes and endnotes shown after their reference, without their raw IDs (#92)."""

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-notes-")
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "essay.docx"

    def extract(self, body: str, footnotes: list[tuple[str, str]], endnotes: list[tuple[str, str]] | None = None,
                **options: Any) -> tuple[str, dict[str, Any]]:
        from pilcrow.extract import extract

        noted_docx(self.path, body, footnotes, endnotes, **options)
        result = extract(self.path)
        self.assertNotIn("[^footnote-", result.prose)
        self.assertNotIn("[^endnote-", result.prose)
        dumped = json.dumps(result.metadata, ensure_ascii=False)
        self.assertNotIn("[^footnote-", dumped)
        self.assertNotIn("[^endnote-", dumped)
        return result.prose, result.metadata

    def test_each_note_follows_the_paragraph_of_its_reference(self) -> None:
        prose, meta = self.extract(claim("First claim.", "1") + claim("Second claim.", "2") + paragraph("Last."),
                                   [("1", "Smith 2020."), ("2", "Jones 2021.")])
        self.assertEqual(prose, "First claim.[^footnote]\n\n[Footnote]\n\nSmith 2020.\n\n[/Footnote]\n\n"
                                "Second claim.[^footnote]\n\n[Footnote]\n\nJones 2021.\n\n[/Footnote]\n\nLast.\n")
        self.assertNotIn(MISSING_NOTE_NOTE, meta["warnings"])
        self.assertNotIn(UNREFERENCED_NOTE_NOTE, meta["warnings"])

    def test_several_references_in_one_paragraph_give_blocks_in_reference_order(self) -> None:
        body = f"<w:p>{run('Both')}{note_ref('2')}{run(' claims.')}{note_ref('1')}</w:p>"
        prose, _ = self.extract(body, [("1", "Part order first."), ("2", "Referenced first.")])
        self.assertEqual(prose, "Both[^footnote] claims.[^footnote]\n\n[Footnote]\n\nReferenced first.\n\n[/Footnote]"
                                "\n\n[Footnote]\n\nPart order first.\n\n[/Footnote]\n")

    def test_endnotes_render_as_endnote_blocks(self) -> None:
        body = claim("Footnoted.", "1") + claim("Endnoted.", "1", kind="endnote")
        prose, _ = self.extract(body, [("1", "A footnote.")], [("1", "An endnote.")])
        self.assertEqual(prose, "Footnoted.[^footnote]\n\n[Footnote]\n\nA footnote.\n\n[/Footnote]\n\n"
                                "Endnoted.[^endnote]\n\n[Endnote]\n\nAn endnote.\n\n[/Endnote]\n")

    def test_a_note_in_a_table_cell_or_text_box_stays_inside_it(self) -> None:
        body = ("<w:tbl><w:tr><w:tc>" + claim("In a cell.", "1") + paragraph("Cell end.") + "</w:tc></w:tr></w:tbl>"
                + anchored("Anchor.", modern_text_box(claim("In a box.", "2"))))
        prose, _ = self.extract(body, [("1", "Cell note."), ("2", "Box note.")])
        self.assertIn("[Cell]\n\nIn a cell.[^footnote]\n\n[Footnote]\n\nCell note.\n\n[/Footnote]\n\nCell end.\n\n[/Row]",
                      prose)
        self.assertIn("[Text box]\n\nIn a box.[^footnote]\n\n[Footnote]\n\nBox note.\n\n[/Footnote]\n\n[/Text box]", prose)

    def test_renumbered_notes_keep_their_companions(self) -> None:
        # LibreOffice renumbers Word's separators -1/0 and notes 1, 2 to 0/1 and 2, 3 on save.
        from pilcrow.extract import extract

        def outputs(first: int) -> dict[str, bytes]:
            ids = [str(first + 2), str(first + 3)]
            body = (f'<w:p>{start("1")}{run("First claim.")}{note_ref(ids[0])}{end("1")}</w:p>'
                    + claim("Second claim.", ids[1]) + claim("End.", ids[0], kind="endnote"))
            noted_docx(self.path, body, [(ids[0], "Smith 2020."), (ids[1], "Jones 2021.")],
                       [(ids[0], "An endnote.")], first=first,
                       extra={"word/comments.xml": comments_part({"1": "Check."})}, relationships=COMMENTS_REL)
            return extract(self.path).outputs()

        word, libreoffice = outputs(-1), outputs(0)
        self.assertEqual(word, libreoffice)
        meta = json.loads(word[".meta.json"])
        self.assertEqual([e.get("anchor") for e in meta["review"] if e["kind"] == "comment"], ["First claim.[^footnote]"])

    def test_editing_a_note_changes_only_its_block(self) -> None:
        body = claim("First.", "1") + claim("Second.", "2")
        before, _ = self.extract(body, [("1", "Smith 2020."), ("2", "Jones 2021.")])
        after, _ = self.extract(body, [("1", "Smith 2020."), ("2", "Jones 2022.")])
        self.assertEqual(after, before.replace("Jones 2021.", "Jones 2022."))

    def test_an_empty_note_reads_empty(self) -> None:
        prose, _ = self.extract(claim("Claim.", "1"), [("1", "")])
        self.assertEqual(prose, "Claim.[^footnote]\n\n[Footnote]\n\n(empty)\n\n[/Footnote]\n")

    def test_a_deleted_reference_shows_neither_marker_nor_block(self) -> None:
        for kind in ("del", "moveFrom"):
            with self.subTest(kind=kind):
                body = (f'<w:p>{run("Kept.")}<w:{kind} w:id="9" w:author="Ada">{note_ref("1")}</w:{kind}></w:p>'
                        + f'<w:{kind} w:id="10" w:author="Ada">{claim("Gone.", "2")}</w:{kind}>' + paragraph("After."))
                prose, meta = self.extract(body, [("1", "Deleted note."), ("2", "Deleted with its paragraph.")])
                self.assertEqual(prose, "Kept.\n\nAfter.\n")
                self.assertNotIn(UNREFERENCED_NOTE_NOTE, meta["warnings"])
                self.assertNotIn(MISSING_NOTE_NOTE, meta["warnings"])

    def test_a_reference_without_a_note_keeps_its_marker_and_warns_once(self) -> None:
        prose, meta = self.extract(claim("One.", "7") + claim("Two.", "8", kind="endnote"), [("1", "Unused.")],
                                   [("1", "Also unused.")])
        self.assertTrue(prose.startswith("One.[^footnote]\n\nTwo.[^endnote]\n\n## Unreferenced notes"), prose)
        self.assertEqual(meta["warnings"].count(MISSING_NOTE_NOTE), 1)

    def test_a_note_no_reference_uses_is_listed_at_the_end(self) -> None:
        body = claim("Claim.", "2") + "<w:sectPr/>"
        prose, meta = self.extract(body, [("1", "Orphan footnote."), ("2", "Used."), ("3", "Another orphan.")],
                                   [("1", "Orphan endnote.")])
        self.assertEqual(prose, "Claim.[^footnote]\n\n[Footnote]\n\nUsed.\n\n[/Footnote]\n\n## Unreferenced notes\n\n"
                                "[Footnote]\n\nOrphan footnote.\n\n[/Footnote]\n\n[Footnote]\n\nAnother orphan.\n\n"
                                "[/Footnote]\n\n[Endnote]\n\nOrphan endnote.\n\n[/Endnote]\n")
        self.assertIn(UNREFERENCED_NOTE_NOTE, meta["warnings"])

    def test_a_second_reference_to_a_shown_note_is_a_marker_only(self) -> None:
        prose, meta = self.extract(claim("Once.", "1") + claim("Twice.", "1"), [("1", "Shown once.")])
        self.assertEqual(prose, "Once.[^footnote]\n\n[Footnote]\n\nShown once.\n\n[/Footnote]\n\nTwice.[^footnote]\n")
        self.assertNotIn(UNREFERENCED_NOTE_NOTE, meta["warnings"])

    def test_a_note_with_a_duplicate_id_is_unreferenced(self) -> None:
        prose, meta = self.extract(claim("Claim.", "1"), [("1", "First of the ID."), ("1", "Second of the ID.")])
        self.assertEqual(prose, "Claim.[^footnote]\n\n[Footnote]\n\nFirst of the ID.\n\n[/Footnote]\n\n"
                                "## Unreferenced notes\n\n[Footnote]\n\nSecond of the ID.\n\n[/Footnote]\n")
        self.assertIn(UNREFERENCED_NOTE_NOTE, meta["warnings"])

    def test_a_reference_inside_a_note_is_a_marker_only(self) -> None:
        # Word never writes one; the note it names is then shown at the end, not nested.
        nested = f'<w:footnote w:id="1">{claim("Outer note.", "2")}</w:footnote>'
        make_docx(self.path, claim("Claim.", "1"), relationships=rel("footnotes", "footnotes", "footnotes.xml"),
                  extra={"word/footnotes.xml": notes_part(nested, note("2", "Inner note."))})
        from pilcrow.extract import extract

        self.assertEqual(extract(self.path).prose,
                         "Claim.[^footnote]\n\n[Footnote]\n\nOuter note.[^footnote]\n\n[/Footnote]\n\n"
                         "## Unreferenced notes\n\n[Footnote]\n\nInner note.\n\n[/Footnote]\n")

    def test_documents_without_note_references_keep_their_companions(self) -> None:
        # Pinned from the companions Pilcrow wrote before #92: headings, a list, a table, a comment,
        # tracked text, a text box, an equation, a header, and a footnotes part with separators
        # only, which Word writes into every document.
        header = f'<w:hdr xmlns:w="{W}">{paragraph("Head")}</w:hdr>'
        body = (paragraph("Title", '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>')
                + list_item("First item.", "1") + list_item("Second item.", "1")
                + f'<w:p>{start("1")}{run("Commented text.")}{end("1")}</w:p>'
                + f'<w:p>{run("Kept ")}<w:ins w:id="5" w:author="Ada">{run("inserted")}</w:ins>'
                + '<w:del w:id="6" w:author="Ada"><w:r><w:delText>gone</w:delText></w:r></w:del></w:p>'
                + "<w:tbl><w:tr><w:tc>" + paragraph("Cell one.") + "</w:tc></w:tr></w:tbl>"
                + anchored("Box:", modern_text_box(paragraph("Inside.")))
                + equation("y") + paragraph("After math.")
                + '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>')
        extra = {"word/comments.xml": comments_part({"1": "Check."}), "word/header1.xml": header,
                 "word/footnotes.xml": notes_part(),
                 "word/numbering.xml": numbering(abstract_num("0", level(0)), num("1", "0"))}
        make_docx(self.path, body, extra=extra, relationships=COMMENTS_REL + NUMBERING_REL
                  + rel("headerRef", "header", "header1.xml") + rel("footnotes", "footnotes", "footnotes.xml"))
        self.assertEqual(extract_outputs(self.path), {
            # Re-pinned when single-line table rows became one line (#111); metadata did not move.
            ".prose.md": "5ea752e4e0a200530b0e8f11171491ebd44b438beb2b96572783f4635cc96d85",
            ".meta.json": "c26a802c2ca31c3ca7a48ba565dfb16458bd2a2b7ac86b1f63cbc7d71fe826b9",
        })


def hf_part(kind: str, *paragraphs: str) -> str:
    """A header (hdr) or footer (ftr) part holding ``paragraphs`` (XML)."""
    return f'<w:{kind} xmlns:w="{W}" xmlns:r="{R}">{"".join(paragraphs)}</w:{kind}>'


def sect_pr(*refs: tuple[str, str, str], title: bool = False) -> str:
    """A w:sectPr with (header|footer, type, rId) references, and w:titlePg when ``title``."""
    return ("<w:sectPr>" + "".join(f'<w:{kind}Reference w:type="{ref_type}" r:id="{rid}"/>' for kind, ref_type, rid in refs)
            + ("<w:titlePg/>" if title else "") + "</w:sectPr>")


def section_end(text: str, *refs: tuple[str, str, str], title: bool = False, runs: str = "") -> str:
    """A paragraph ending a section: its text, then its w:sectPr in w:pPr."""
    return f"<w:p><w:pPr>{sect_pr(*refs, title=title)}</w:pPr>{run(text)}{runs}</w:p>"


SETTINGS_REL = rel("settings", "settings", "settings.xml")


def settings(even: str | None = None) -> str:
    """word/settings.xml, with w:evenAndOddHeaders (``""`` for no w:val) unless ``even`` is None."""
    flag = "" if even is None else ("<w:evenAndOddHeaders/>" if even == "" else f'<w:evenAndOddHeaders w:val="{even}"/>')
    return f'<w:settings xmlns:w="{W}">{flag}<w:defaultTabStop w:val="720"/></w:settings>'


class HeaderFooterTests(unittest.TestCase):
    """Headers and footers show with the section that uses them, without part names (#98)."""

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory(prefix="pilcrow-headers-")
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def extraction(self, body: str, parts: dict[str, str], *, extra: dict[str, str] | None = None,
                   relationships: str = "", name: str = "essay.docx") -> Any:
        """Extract a DOCX whose header and footer ``parts`` (``word/header1.xml``: XML) are related
        to the document by their file name as relationship ID (``header1``)."""
        from pilcrow.extract import extract

        rels = "".join(rel(Path(part).stem, "header" if "header" in part else "footer", Path(part).name)
                       for part in parts)
        path = self.root / name
        make_docx(path, body, extra={**parts, **(extra or {})}, relationships=rels + relationships)
        return extract(path)

    def extract(self, body: str, parts: dict[str, str], **kwargs: Any) -> tuple[str, dict[str, Any]]:
        result = self.extraction(body, parts, **kwargs)
        return result.prose, result.metadata

    def assert_no_part_names(self, *results: Any) -> None:
        for result in results:
            for text in (result.prose, json.dumps(result.metadata)):
                self.assertNotIn("word/header", text)
                self.assertNotIn("word/footer", text)

    def test_a_libreoffice_save_without_edits_changes_nothing(self) -> None:
        # The #98 reproduction: LibreOffice writes the default header and footer as the
        # second of three parts each, an empty even-page part first and a copy as the
        # first-page part, without w:titlePg or w:evenAndOddHeaders, so Word shows only the
        # default pair.
        from pilcrow.review import review

        head = paragraph("Running head")
        foot = (f'<w:p>{run("Page ")}<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>'
                + paragraph("Confidential footer"))
        body = paragraph("Body text.")
        word = self.extraction(
            body + sect_pr(("header", "default", "header1"), ("footer", "default", "footer1")),
            {"word/header1.xml": hf_part("hdr", head), "word/footer1.xml": hf_part("ftr", foot)}, name="word.docx")
        libreoffice = self.extraction(
            body + sect_pr(("header", "even", "header1"), ("header", "default", "header2"), ("header", "first", "header3"),
                           ("footer", "even", "footer1"), ("footer", "default", "footer2"), ("footer", "first", "footer3")),
            {"word/header1.xml": hf_part("hdr", "<w:p/>"), "word/header2.xml": hf_part("hdr", head),
             "word/header3.xml": hf_part("hdr", head), "word/footer1.xml": hf_part("ftr", "<w:p/>"),
             "word/footer2.xml": hf_part("ftr", foot), "word/footer3.xml": hf_part("ftr", foot)},
            extra={"word/settings.xml": settings()}, relationships=SETTINGS_REL, name="lo.docx")
        self.assertEqual(word.prose, "[Header]\n\nRunning head\n\n[/Header]\n\nBody text.\n\n"
                                     "[Footer]\n\nPage [PAGE]\n\nConfidential footer\n\n[/Footer]\n")
        self.assertEqual(libreoffice.outputs(), word.outputs())
        report, changed = review(word, libreoffice)
        self.assertFalse(changed, report)
        self.assertTrue(report.startswith("Prose: no changes\n"), report)
        self.assertEqual(word.metadata["fields"], [field_entry("PAGE", "footer")])
        self.assertIn(HEADER_FOOTER_NOTE, word.metadata["warnings"])
        self.assert_no_part_names(word, libreoffice)

    def test_a_new_first_section_adds_only_its_own_text_and_header(self) -> None:
        # The #98 reproduction: a Preface section inserted first takes header1.xml, and the
        # chapters' headers move to header2.xml and header3.xml.
        from pilcrow.review import review

        def chapters(first: int) -> str:
            return (section_end("Chapter A text.", ("header", "default", f"header{first}"))
                    + paragraph("Chapter B text.") + sect_pr(("header", "default", f"header{first + 1}")))

        before = self.extraction(chapters(1), {"word/header1.xml": hf_part("hdr", paragraph("Chapter A head")),
                                               "word/header2.xml": hf_part("hdr", paragraph("Chapter B head"))},
                                 name="before.docx")
        after = self.extraction(section_end("Preface text.", ("header", "default", "header1")) + chapters(2),
                                {"word/header1.xml": hf_part("hdr", paragraph("Preface head")),
                                 "word/header2.xml": hf_part("hdr", paragraph("Chapter A head")),
                                 "word/header3.xml": hf_part("hdr", paragraph("Chapter B head"))}, name="after.docx")
        self.assertEqual(before.prose, "[Header]\n\nChapter A head\n\n[/Header]\n\nChapter A text.\n\n"
                                       "[Header]\n\nChapter B head\n\n[/Header]\n\nChapter B text.\n")
        self.assertEqual(after.prose, "[Header]\n\nPreface head\n\n[/Header]\n\nPreface text.\n\n" + before.prose)
        report, changed = review(before, after)
        self.assertTrue(changed)
        diff = report.split("\n\n", 1)[0].splitlines()[1:]
        # Only the new section's lines are added; the chapters' headers are unchanged context.
        self.assertEqual([line for line in diff if line[:1] in "+-~" and line[1:].strip()
                          and not line.startswith(("+++", "---"))],
                         ["+[Header]", "+Preface head", "+[/Header]", "+Preface text."], report)
        self.assert_no_part_names(before, after)

    def test_first_page_headers_show_only_with_different_first_page(self) -> None:
        def prose(first_text: str, *, title: bool) -> tuple[str, dict[str, Any]]:
            return self.extract(paragraph("Body.") + sect_pr(("header", "default", "header1"), ("header", "first", "header2"),
                                                             ("footer", "first", "footer1"), title=title),
                                {"word/header1.xml": hf_part("hdr", paragraph("Default head")),
                                 "word/header2.xml": hf_part("hdr", paragraph(first_text)),
                                 "word/footer1.xml": hf_part("ftr", paragraph("First foot"))})

        off, meta = prose("First head", title=False)
        self.assertEqual(off, "[Header]\n\nDefault head\n\n[/Header]\n\nBody.\n")
        self.assertIn(HEADER_FOOTER_NOTE, meta["warnings"])
        # Editing an inactive first-page header changes nothing; the coverage note discloses it.
        self.assertEqual(prose("Edited first head", title=False), (off, meta))
        on, _ = prose("First head", title=True)
        self.assertEqual(on, "[Header]\n\nDefault head\n\n[/Header]\n\n[First-page header]\n\nFirst head\n\n"
                             "[/First-page header]\n\nBody.\n\n[First-page footer]\n\nFirst foot\n\n[/First-page footer]\n")
        self.assertEqual(prose("Edited first head", title=True)[0], on.replace("First head", "Edited first head"))
        # w:titlePg w:val="0" is off.
        self.assertEqual(self.extract(paragraph("Body.") + sect_pr(("header", "first", "header1")).replace(
            "</w:sectPr>", '<w:titlePg w:val="0"/></w:sectPr>'), {"word/header1.xml": hf_part("hdr", paragraph("First"))})[0],
            "Body.\n")

    def test_even_page_headers_show_only_with_different_odd_and_even_pages(self) -> None:
        parts = {"word/header1.xml": hf_part("hdr", paragraph("Odd head")),
                 "word/header2.xml": hf_part("hdr", paragraph("Even head"))}
        body = paragraph("Body.") + sect_pr(("header", "even", "header2"), ("header", "default", "header1"))
        for even, shown in ((None, False), ("", True), ("1", True), ("true", True), ("0", False), ("off", False)):
            with self.subTest(even=even):
                prose, _ = self.extract(body, parts, extra={"word/settings.xml": settings(even)}, relationships=SETTINGS_REL)
                block = "[Even-page header]\n\nEven head\n\n[/Even-page header]\n\n" if shown else ""
                self.assertEqual(prose, f"[Header]\n\nOdd head\n\n[/Header]\n\n{block}Body.\n")
        # Without a settings part there are no even-page headers.
        self.assertEqual(self.extract(body, parts)[0], "[Header]\n\nOdd head\n\n[/Header]\n\nBody.\n")

    def test_sections_inherit_headers_and_a_shared_part_shows_once(self) -> None:
        parts = {"word/header1.xml": hf_part("hdr", paragraph("Head one")),
                 "word/header2.xml": hf_part("hdr", paragraph("Head two")),
                 "word/footer1.xml": hf_part("ftr", paragraph("Foot one"))}
        # Section 2 has no references, so it inherits section 1's; section 3 names header1 again.
        body = (section_end("One.", ("header", "default", "header1"), ("footer", "default", "footer1"))
                + section_end("Two.") + paragraph("Three.") + sect_pr(("header", "default", "header1")))
        prose, _ = self.extract(body, parts)
        self.assertEqual(prose, "[Header]\n\nHead one\n\n[/Header]\n\nOne.\n\n[Footer]\n\nFoot one\n\n[/Footer]\n\n"
                                "Two.\n\nThree.\n")
        # A section's own header shows at its start, after the previous section's footer.
        body = (section_end("One.", ("header", "default", "header1"), ("footer", "default", "footer1"))
                + section_end("Two.", ("header", "default", "header2")) + paragraph("Three.")
                + sect_pr(("header", "default", "header1")))
        prose, _ = self.extract(body, parts)
        self.assertEqual(prose, "[Header]\n\nHead one\n\n[/Header]\n\nOne.\n\n[Footer]\n\nFoot one\n\n[/Footer]\n\n"
                                "[Header]\n\nHead two\n\n[/Header]\n\nTwo.\n\nThree.\n")
        # An inherited first-page header shows where Different First Page turns it on.
        body = (section_end("One.", ("header", "default", "header1"), ("header", "first", "header2"))
                + paragraph("Two.") + sect_pr(title=True))
        prose, _ = self.extract(body, parts)
        self.assertEqual(prose, "[Header]\n\nHead one\n\n[/Header]\n\nOne.\n\n"
                                "[First-page header]\n\nHead two\n\n[/First-page header]\n\nTwo.\n")

    def test_images_of_headers_word_does_not_show_are_left_out(self) -> None:
        # An image only an inactive first-page header uses neither warns nor names its part, so
        # adding, renaming or swapping it changes nothing; the active header's image is recorded.
        def outputs(first: str, media: dict[str, str]) -> dict[str, bytes]:
            rels = "".join(image_rel(Path(name).stem, "media/" + Path(name).name) for name in media)
            return self.extraction(
                paragraph("Body.") + sect_pr(("header", "default", "header1"), ("header", "first", "header2")),
                {"word/header1.xml": hf_part("hdr", anchored("Logo:", picture("logo"))),
                 "word/header2.xml": hf_part("hdr", first)},
                extra={"word/media/logo.png": "logo", "word/_rels/header1.xml.rels":
                       f'<Relationships xmlns="{PKG_R}">{image_rel("logo", "media/logo.png")}</Relationships>',
                       "word/_rels/header2.xml.rels": f'<Relationships xmlns="{PKG_R}">{rels}</Relationships>',
                       **media}).outputs()

        plain = outputs(paragraph("First"), {})
        meta = json.loads(plain[".meta.json"])
        self.assertEqual(meta["images"], [image_entry("logo", "header")])
        self.assertFalse(any("Unrendered package part" in warning for warning in meta["warnings"]))
        for name, data in (("word/media/seal.png", "seal"), ("word/media/renamed.png", "seal"),
                           ("word/media/logo.png", "logo")):
            with self.subTest(name=name):
                rid = Path(name).stem
                self.assertEqual(outputs(anchored("First", picture(rid)), {name: data}), plain)

    def test_unreferenced_and_missing_references_show_nothing(self) -> None:
        parts = {"word/header1.xml": hf_part("hdr", paragraph("Orphan head"))}
        prose, meta = self.extract(paragraph("Body.") + "<w:sectPr/>", parts)
        self.assertEqual(prose, "Body.\n")
        self.assertIn(HEADER_FOOTER_NOTE, meta["warnings"])
        self.assertFalse(any("Unrendered package part" in warning for warning in meta["warnings"]))
        # A reference to an unknown relationship shows no header.
        prose, _ = self.extract(paragraph("Body.") + sect_pr(("header", "default", "nope")), parts)
        self.assertEqual(prose, "Body.\n")
        # A section break inside a content control still ends its section.
        sdt = f'<w:sdt><w:sdtContent>{section_end("One.", ("header", "default", "header1"))}</w:sdtContent></w:sdt>'
        prose, _ = self.extract(sdt + paragraph("Two.") + "<w:sectPr/>", parts)
        self.assertEqual(prose, "[Header]\n\nOrphan head\n\n[/Header]\n\nOne.\n\nTwo.\n")

    def test_footers_follow_the_notes_and_boxes_of_the_section_end(self) -> None:
        parts = {"word/footer1.xml": hf_part("ftr", paragraph("Foot")),
                 "word/footnotes.xml": notes_part(note("1", "A note.")),
                 "word/header1.xml": hf_part("hdr", paragraph("Next head"))}
        body = (section_end("End.", ("footer", "default", "footer1"),
                            runs=note_ref("1") + f"<w:r>{vml_text_box(paragraph('Boxed.'))}</w:r>")
                + paragraph("Next.") + sect_pr(("header", "default", "header1")))
        prose, _ = self.extract(body, parts, relationships=rel("footnotes", "footnotes", "footnotes.xml"))
        self.assertEqual(prose, "End.[^footnote]\n\n[Footnote]\n\nA note.\n\n[/Footnote]\n\n[Text box]\n\nBoxed.\n\n"
                                "[/Text box]\n\n[Footer]\n\nFoot\n\n[/Footer]\n\n[Header]\n\nNext head\n\n[/Header]\n\nNext.\n")

    def test_tables_notes_fields_and_comments_in_headers_and_footers(self) -> None:
        from pilcrow.review import review

        def footer(field: str) -> str:
            return hf_part("ftr", f'<w:p>{start("1")}{run("Signed")}{end("1")}{field}</w:p>')

        header = hf_part("hdr", "<w:tbl><w:tr><w:tc>" + paragraph("Cell head") + "</w:tc></w:tr></w:tbl>"
                         + claim("Noted head", "1"))
        body = paragraph("Body.") + sect_pr(("header", "default", "header1"), ("footer", "default", "footer1"))
        extra = {"word/comments.xml": comments_part({"1": "Check."}), "word/footnotes.xml": notes_part(note("1", "Head note."))}
        relationships = COMMENTS_REL + rel("footnotes", "footnotes", "footnotes.xml")
        before = self.extraction(body, {"word/header1.xml": header, "word/footer1.xml": footer("")},
                                 extra=extra, relationships=relationships, name="before.docx")
        quote = complex_field(code(' QUOTE "x" '), run("x"))
        after = self.extraction(body, {"word/header1.xml": header, "word/footer1.xml": footer(quote)},
                                extra=extra, relationships=relationships, name="after.docx")
        self.assertEqual(before.prose, "[Header]\n\n[Table]\n\n| Cell head |\n\n[/Table]\n\n"
                                       "Noted head[^footnote]\n\n[Footnote]\n\nHead note.\n\n[/Footnote]\n\n[/Header]\n\n"
                                       "Body.\n\n[Footer]\n\nSigned\n\n[/Footer]\n")
        comment = next(entry for entry in before.metadata["review"] if entry["kind"] == "comment")
        self.assertEqual((comment["anchor"], comment["anchor_part"]), ("Signed", "footer"))
        self.assertEqual(after.metadata["fields"], [field_entry('QUOTE "x"', "footer")])
        report, changed = review(before, after)
        self.assertTrue(changed)
        self.assertIn('field 1 (QUOTE) in footer', report)
        self.assert_no_part_names(before, after)

    def test_a_deleted_paragraph_mark_at_a_section_break_does_not_join_sections(self) -> None:
        first = f'<w:p><w:pPr>{mark()}{sect_pr(("footer", "default", "footer1"))}</w:pPr>{run("Section one.")}</w:p>'
        second = paragraph("Section two.") + sect_pr(("header", "default", "header1"))
        prose, meta = self.extract(first + second, {"word/footer1.xml": hf_part("ftr", paragraph("Foot one")),
                                                    "word/header1.xml": hf_part("hdr", paragraph("Head two"))})
        self.assertEqual(prose, "Section one.\n\n[Footer]\n\nFoot one\n\n[/Footer]\n\n"
                                "[Header]\n\nHead two\n\n[/Header]\n\nSection two.\n")
        self.assertIn(TRACKED_FORMATTING, meta["warnings"])

    def page_field(self, instruction: str) -> str:
        """A footer-style paragraph: "Page " and a complex PAGE field with ``instruction``."""
        return f'<w:p>{run("Page ")}{complex_field(code(instruction), run("1"))}</w:p>'

    def test_a_libreoffice_empty_first_page_header_and_dropped_mergeformat_change_nothing(self) -> None:
        # The #172 reproduction. Word: Different First Page with no first-page reference, so the
        # first page shows no header, and a default header holding PAGE \* MERGEFORMAT.
        # LibreOffice: an explicit empty first-page header part, and the field without the switch.
        from pilcrow.review import review

        body = paragraph("Body text.")
        word = self.extraction(
            body + sect_pr(("header", "default", "header1"), title=True),
            {"word/header1.xml": hf_part("hdr", self.page_field(r" PAGE   \* MERGEFORMAT "))}, name="word.docx")
        libreoffice = self.extraction(
            body + sect_pr(("header", "default", "header1"), ("header", "first", "header2"), title=True),
            {"word/header1.xml": hf_part("hdr", self.page_field(" PAGE ")),
             "word/header2.xml": hf_part("hdr", '<w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr></w:p>')},
            name="lo.docx")
        self.assertEqual(word.prose, "[Header]\n\nPage [PAGE]\n\n[/Header]\n\nBody text.\n")
        self.assertEqual(libreoffice.outputs(), word.outputs())
        report, changed = review(word, libreoffice)
        self.assertFalse(changed, report)
        self.assertTrue(report.startswith("Prose: no changes\n"), report)

    def test_an_empty_part_shows_no_block_where_no_reference_would_show_nothing(self) -> None:
        # #172: an empty header or footer part (no prose, nothing recorded) in the first section,
        # where a missing reference would also show nothing, reads like that missing reference.
        empty = {"word/header9.xml": hf_part("hdr", "<w:p/>", paragraph(" ")),
                 "word/footer9.xml": hf_part("ftr", "<w:p><w:r><w:tab/></w:r></w:p>")}
        settings_part = {"word/settings.xml": settings("")}
        for kind, ref_type, rid in (("header", "default", "header9"), ("footer", "default", "footer9"),
                                    ("header", "first", "header9"), ("footer", "first", "footer9"),
                                    ("header", "even", "header9"), ("footer", "even", "footer9")):
            with self.subTest(kind=kind, ref_type=ref_type):
                part = f"word/{rid}.xml"
                with_part = self.extraction(paragraph("Body.") + sect_pr((kind, ref_type, rid), title=True),
                                            {part: empty[part]}, extra=settings_part, relationships=SETTINGS_REL,
                                            name="with.docx")
                without = self.extraction(paragraph("Body.") + sect_pr(title=True), {},
                                          extra=settings_part, relationships=SETTINGS_REL, name="without.docx")
                self.assertEqual(with_part.prose, "Body.\n")
                self.assertNotIn(HEADER_FOOTER_NOTE, with_part.metadata["warnings"])
                self.assertEqual(with_part.outputs(), without.outputs())
        # In a later section too, when the part it replaces is missing or itself empty: section 2's
        # empty header replaces none, section 3's replaces section 2's empty one.
        parts = {**empty, "word/header8.xml": hf_part("hdr", "<w:p/>"),
                 "word/footer1.xml": hf_part("ftr", paragraph("Foot"))}
        body = (section_end("One.", ("footer", "default", "footer1")) + section_end("Two.", ("header", "default", "header9"))
                + paragraph("Three.") + sect_pr(("header", "default", "header8")))
        prose, _ = self.extract(body, parts)
        self.assertEqual(prose, "One.\n\n[Footer]\n\nFoot\n\n[/Footer]\n\nTwo.\n\nThree.\n")
        # Section breaks whose blocks are all left out leave no gap, at the start or in the middle.
        body = (section_end("One.", ("header", "default", "header9")) + section_end("", ("header", "default", "header8"))
                + paragraph("Three.") + sect_pr())
        self.assertEqual(self.extract(body, parts)[0], "One.\n\nThree.\n")
        body = "<w:p><w:pPr>" + sect_pr(("header", "default", "header9")) + "</w:pPr></w:p>" + paragraph("Two.") + sect_pr()
        self.assertEqual(self.extract(body, parts)[0], "Two.\n")

    def test_an_empty_part_that_blanks_out_an_inherited_header_keeps_its_block(self) -> None:
        # #172: the header text on those pages changes, so prose still shows it.
        parts = {"word/header1.xml": hf_part("hdr", paragraph("Running head")),
                 "word/header2.xml": hf_part("hdr", "<w:p/>"),
                 "word/header3.xml": hf_part("hdr", "<w:p/>")}
        body = (section_end("One.", ("header", "default", "header1")) + section_end("Two.", ("header", "default", "header2"))
                + paragraph("Three.") + sect_pr(("header", "default", "header3")))
        prose, _ = self.extract(body, parts)
        # Section 3's empty header replaces section 2's empty one, so it shows no block.
        self.assertEqual(prose, "[Header]\n\nRunning head\n\n[/Header]\n\nOne.\n\n"
                                "[Header]\n\n(empty)\n\n[/Header]\n\nTwo.\n\nThree.\n")
        # An inherited first-page header Word never showed before (no Different First Page in
        # section 1) is not read, so an empty part replacing it keeps its block.
        body = (section_end("One.", ("header", "first", "header1")) + paragraph("Two.")
                + sect_pr(("header", "first", "header2"), title=True))
        self.assertEqual(self.extract(body, parts)[0],
                         "One.\n\n[First-page header]\n\n(empty)\n\n[/First-page header]\n\nTwo.\n")
        # Reusing section 1's suppressed empty part in section 3 to clear section 2's running head
        # still shows the clearing (empty) block in section 3.
        body = (section_end("One.", ("header", "default", "header2")) + section_end("Two.", ("header", "default", "header1"))
                + paragraph("Three.") + sect_pr(("header", "default", "header2")))
        self.assertEqual(self.extract(body, parts)[0],
                         "One.\n\n[Header]\n\nRunning head\n\n[/Header]\n\nTwo.\n\n[Header]\n\n(empty)\n\n[/Header]\n\nThree.\n")

    def test_a_part_with_only_an_image_a_field_or_a_text_box_is_not_empty(self) -> None:
        image_rels = {"word/media/logo.png": "logo", "word/_rels/header1.xml.rels":
                      f'<Relationships xmlns="{PKG_R}">{image_rel("logo", "media/logo.png")}</Relationships>'}
        for name, content, extra, shown in (
                ("image", f"<w:p><w:r>{picture('logo')}</w:r></w:p>", image_rels, "[Image"),
                ("field", f'<w:p>{complex_field(code(" PAGE "), run("1"))}</w:p>', {}, "[PAGE]"),
                # A field with no saved result still records its fingerprint, so its block stays.
                ("empty field", f'<w:p>{complex_field(code(" REF _Ref1 "), "")}</w:p>', {}, "(empty)"),
                ("text box", f"<w:p><w:r>{vml_text_box(paragraph('Boxed.'))}</w:r></w:p>", {}, "[Text box]")):
            with self.subTest(name=name):
                prose, _ = self.extract(paragraph("Body.") + sect_pr(("header", "default", "header1")),
                                        {"word/header1.xml": hf_part("hdr", content)}, extra=extra)
                self.assertTrue(prose.startswith("[Header]\n\n"), prose)
                self.assertIn(shown, prose)

    def test_documents_without_headers_or_footers_keep_their_companions(self) -> None:
        # The NoteTests pin's document without its header, with section breaks: unchanged by #98.
        path = self.root / "essay.docx"
        body = (paragraph("Title", '<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>')
                + list_item("First item.", "1") + list_item("Second item.", "1")
                + f'<w:p>{start("1")}{run("Commented text.")}{end("1")}</w:p>'
                + section_end("Section end.")
                + f'<w:p>{run("Kept ")}<w:ins w:id="5" w:author="Ada">{run("inserted")}</w:ins>'
                + '<w:del w:id="6" w:author="Ada"><w:r><w:delText>gone</w:delText></w:r></w:del></w:p>'
                + "<w:tbl><w:tr><w:tc>" + paragraph("Cell one.") + "</w:tc></w:tr></w:tbl>"
                + anchored("Box:", modern_text_box(paragraph("Inside.")))
                + equation("y") + paragraph("After math.") + claim("Claim.", "1")
                + '<w:sectPr><w:titlePg/></w:sectPr>')
        extra = {"word/comments.xml": comments_part({"1": "Check."}),
                 "word/footnotes.xml": notes_part(note("1", "A note.")), "word/settings.xml": settings(""),
                 "word/numbering.xml": numbering(abstract_num("0", level(0)), num("1", "0"))}
        make_docx(path, body, extra=extra, relationships=COMMENTS_REL + NUMBERING_REL + SETTINGS_REL
                  + rel("footnotes", "footnotes", "footnotes.xml"))
        self.assertEqual(extract_outputs(path), {
            # Re-pinned when single-line table rows became one line (#111); metadata did not move.
            ".prose.md": "41c559c3ae5378c620ddaabfafc963d5f3725e49e286bd47f61caf636b066f5d",
            ".meta.json": "c4979476aa2782fa5bb1b72fcb7e0e005417b9274db8ba5d6ae2476558b4a715",
        })


if __name__ == "__main__":
    unittest.main()
