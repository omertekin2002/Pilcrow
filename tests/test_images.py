"""Pictures in prose: ``[Image <hash>: <alt text>]`` instead of a placeholder (issue #132).

Run with ``python -m unittest discover -s tests -v`` from the project root.
"""

from __future__ import annotations

import hashlib
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
import unittest.mock
from pathlib import Path
from typing import Any

from pilcrow.extract import Extraction, extract
from pilcrow.review import prose_diff

try:
    from .test_cli import (
        FOOTNOTES_REL,
        IMAGE_ALT_NOTE,
        IMAGE_NOTE,
        MC,
        MISSING_IMAGE_NOTE,
        PIC,
        PKG_R,
        PROJECT,
        VML_O,
        WP,
        A,
        R,
        V,
        W,
        anchored,
        drawing_text_box,
        image_rel,
        make_docx,
        modern_text_box,
        ole_object,
        paragraph,
        quoted,
        run,
        short_hash,
        vml_picture,
        vml_text_box,
        vml_wordart,
    )
except ImportError:  # discovered with -s tests: the directory itself is on sys.path
    from test_cli import (  # type: ignore[no-redef]
        FOOTNOTES_REL,
        IMAGE_ALT_NOTE,
        IMAGE_NOTE,
        MC,
        MISSING_IMAGE_NOTE,
        PIC,
        PKG_R,
        PROJECT,
        VML_O,
        WP,
        A,
        R,
        V,
        W,
        anchored,
        drawing_text_box,
        image_rel,
        make_docx,
        modern_text_box,
        ole_object,
        paragraph,
        quoted,
        run,
        short_hash,
        vml_picture,
        vml_text_box,
        vml_wordart,
    )


UNSUPPORTED_DRAWING = "Unsupported drawing: content is not rendered in prose; inspect the DOCX in Word."
SVG = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
WPG = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
PNG = "png picture bytes"
JPEG = "jpeg picture bytes"


def blip(rid: str, attribute: str = "embed", svg: str | None = None) -> str:
    extension = ("" if svg is None else
                 f'<a:extLst><a:ext uri="{{96DAC541-7B7A-43D3-8B79-37D633B846F1}}">'
                 f'<asvg:svgBlip xmlns:asvg="{SVG}" r:embed="{svg}"/></a:ext></a:extLst>')
    return f'<a:blip r:{attribute}="{rid}">{extension}</a:blip>'


def pic(rid: str = "rId5", *, own: str | None = None, attribute: str = "embed", svg: str | None = None) -> str:
    """A pic:pic with its own non-visual properties, optionally with alt text there (``own``)."""
    own_attr = "" if own is None else f' descr="{quoted(own)}"'
    return (f'<pic:pic xmlns:pic="{PIC}"><pic:nvPicPr><pic:cNvPr id="0" name="image.png"{own_attr}/><pic:cNvPicPr/>'
            f'</pic:nvPicPr><pic:blipFill>{blip(rid, attribute, svg)}</pic:blipFill></pic:pic>')


def figure(rid: str = "rId5", descr: str | None = None, title: str | None = None, *, floating: bool = False,
           own: str | None = None, attribute: str = "embed", svg: str | None = None, content: str | None = None) -> str:
    """A w:drawing as Word writes it, inline (wp:inline) or floating (wp:anchor), holding one
    picture (or ``content``) with alt text on its wp:docPr."""
    props = "".join(f' {key}="{quoted(value)}"' for key, value in (("descr", descr), ("title", title)) if value is not None)
    graphic = (f'<wp:docPr id="1" name="Picture 1"{props}/><a:graphic xmlns:a="{A}"><a:graphicData uri="{PIC}">'
               f'{pic(rid, own=own, attribute=attribute, svg=svg) if content is None else content}'
               '</a:graphicData></a:graphic>')
    if floating:
        return (f'<w:drawing><wp:anchor xmlns:wp="{WP}" distT="0" distB="0" behindDoc="0" locked="0" layoutInCell="1" '
                'allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0'
                '</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset>'
                f'</wp:positionV><wp:extent cx="914400" cy="914400"/><wp:wrapSquare wrapText="bothSides"/>{graphic}'
                '</wp:anchor></w:drawing>')
    return f'<w:drawing><wp:inline xmlns:wp="{WP}"><wp:extent cx="914400" cy="914400"/>{graphic}</wp:inline></w:drawing>'


def in_run(shape: str) -> str:
    return f"<w:r>{shape}</w:r>"


def cell(content: str) -> str:
    return f"<w:tc>{content}</w:tc>"


def table(*rows: str) -> str:
    return "<w:tbl>" + "".join(f"<w:tr>{row}</w:tr>" for row in rows) + "</w:tbl>"


class PictureCase(unittest.TestCase):
    """Builds a DOCX around a body (with image1.png as rId5 by default) and extracts it."""

    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def export(self, body: str, *, media: dict[str, str] | None = None, relationships: str | None = None,
               extra: dict[str, str] | None = None, name: str = "essay.docx") -> tuple[str, dict[str, Any]]:
        result = self.extraction(body, media=media, relationships=relationships, extra=extra, name=name)
        return result.prose, result.metadata

    def extraction(self, body: str, *, media: dict[str, str] | None = None, relationships: str | None = None,
                   extra: dict[str, str] | None = None, name: str = "essay.docx") -> Extraction:
        media = {"image1.png": PNG} if media is None else media
        parts = {f"word/media/{part}": data for part, data in media.items()}
        parts.update(extra or {})
        if relationships is None:
            relationships = image_rel("rId5", "media/image1.png")
        make_docx(self.root / name, body, extra=parts, relationships=relationships)
        return extract(self.root / name)


class PictureLineTests(PictureCase):
    # Rendering and position

    def test_inline_and_floating_pictures_show_their_hash_and_label(self) -> None:
        for floating in (False, True):
            with self.subTest(floating=floating):
                prose, meta = self.export(anchored("Figure: ", figure(descr="Sales by region.", floating=floating))
                                          + paragraph("After."))
                self.assertEqual(prose, f"Figure: [Image {short_hash(PNG)}: Sales by region.]\n\nAfter.\n")
                self.assertNotIn(UNSUPPORTED_DRAWING, meta["warnings"])
                self.assertIn(IMAGE_ALT_NOTE, meta["warnings"])
                prose, meta = self.export(anchored("Figure: ", figure(floating=floating)))
                self.assertEqual(prose, f"Figure: [Image {short_hash(PNG)}]\n")
                self.assertNotIn(UNSUPPORTED_DRAWING, meta["warnings"])
                self.assertIn(IMAGE_NOTE, meta["warnings"])

    def test_the_line_sits_where_the_placeholder_was(self) -> None:
        body = f'<w:p>{run("Before ")}{in_run(figure(descr="Chart"))}{run(" after.")}</w:p>'
        prose, _ = self.export(body)
        self.assertEqual(prose, f"Before [Image {short_hash(PNG)}: Chart] after.\n")
        # A drawing directly in the body (outside a paragraph) is a block of its own, without marks.
        prose, _ = self.export(paragraph("Above.") + figure(descr="Loose") + paragraph("Below."))
        self.assertEqual(prose, f"Above.\n\n[Image {short_hash(PNG)}: Loose]\n\nBelow.\n")
        self.assertNotIn("\x01", prose)

    def test_pictures_in_cells_headers_footnotes_and_text_boxes(self) -> None:
        line = f"[Image {short_hash(PNG)}: Logo]"
        header = f'<w:hdr xmlns:w="{W}" xmlns:r="{R}">{anchored("Header ", figure(descr="Logo"))}</w:hdr>'
        footnotes = (f'<w:footnotes xmlns:w="{W}" xmlns:r="{R}"><w:footnote w:id="1">'
                     f'{anchored("Note ", figure(descr="Logo"))}</w:footnote></w:footnotes>')
        body = (table(cell(paragraph("Region")) + cell(anchored("", figure(descr="Logo"))))
                + anchored("Boxed:", modern_text_box(anchored("In box ", figure(descr="Logo"))))
                + '<w:p><w:r><w:t>Noted.</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>'
                + '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>')
        rels = image_rel("rId5", "media/image1.png")
        prose, meta = self.export(body, extra={
            "word/header1.xml": header, "word/footnotes.xml": footnotes,
            "word/_rels/header1.xml.rels": f'<Relationships xmlns="{PKG_R}">{rels}</Relationships>',
            "word/_rels/footnotes.xml.rels": f'<Relationships xmlns="{PKG_R}">{rels}</Relationships>',
        }, relationships=rels + FOOTNOTES_REL + f'<Relationship Id="headerRef" Type="{R}/header" Target="header1.xml"/>')
        self.assertIn(f"[Header]\n\nHeader {line}\n\n[/Header]", prose)
        self.assertIn(f"[Table]\n\n| Region | {line} |\n\n[/Table]", prose, "a one-line row stays one line")
        self.assertIn(f"[Text box]\n\nIn box {line}\n\n[/Text box]", prose)
        self.assertIn(f"[Footnote]\n\nNote {line}\n\n[/Footnote]", prose)
        self.assertNotIn("Unsupported", prose)
        self.assertNotIn(UNSUPPORTED_DRAWING, meta["warnings"])
        self.assertEqual(len(meta["images"]), 4)

    def test_headings_lists_links_and_comment_anchors_show_the_line_without_marks(self) -> None:
        heading = (f'<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr>{run("Results ")}'
                   f'{in_run(figure(descr="Icon"))}</w:p>')
        link = f'<w:p><w:hyperlink r:id="link">{run("See ")}{in_run(figure(descr="Map"))}</w:hyperlink></w:p>'
        prose, meta = self.export(heading + link, relationships=image_rel("rId5", "media/image1.png")
                                  + f'<Relationship Id="link" Type="{R}/hyperlink" Target="https://example.invalid/" '
                                    'TargetMode="External"/>')
        self.assertEqual(prose, f"# Results [Image {short_hash(PNG)}: Icon]\n\nSee [Image {short_hash(PNG)}: Map]\n")
        self.assertEqual(meta["hyperlinks"][0]["text"], f"See [Image {short_hash(PNG)}: Map]")

    # Labels

    def test_label_precedence(self) -> None:
        cases = (
            ({"descr": "Described", "title": "Titled"}, f"[Image {short_hash(PNG)}: Described]"),
            ({"title": "Titled"}, f"[Image {short_hash(PNG)}: Titled]"),
            ({"own": "Own description"}, f"[Image {short_hash(PNG)}: Own description]"),
            ({"descr": "", "title": ""}, f"[Image {short_hash(PNG)}]"),
            ({}, f"[Image {short_hash(PNG)}]"),
        )
        for options, line in cases:
            with self.subTest(options=options):
                prose, _ = self.export(anchored("", figure(**options)))
                self.assertEqual(prose, line + "\n")

    def test_alt_text_stays_on_one_escaped_line(self) -> None:
        descr = "Costs rose. Then\nthey fell] *sharply* by 3\\4.  Done."
        body = f'<w:p>{run("First sentence. ")}{in_run(figure(descr=descr))}{run(" Second sentence.")}</w:p>'
        prose, meta = self.export(body)
        line = f"[Image {short_hash(PNG)}: Costs rose. Then they fell\\] *sharply* by 3\\\\4. Done.]"
        self.assertEqual(prose, f"First sentence.\n{line} Second sentence.\n")
        self.assertEqual(meta["images"][0]["alt"], "Costs rose. Then they fell] *sharply* by 3\\4. Done.")

    # Linked and missing pictures

    def test_linked_and_missing_pictures(self) -> None:
        body = (anchored("Linked: ", figure("linked", "Remote", attribute="link"))
                + anchored("Linked bare: ", figure("linked", attribute="link"))
                + anchored("No relationship: ", figure("nowhere", "Lost"))
                + anchored("No part: ", figure("lost")))
        relationships = (image_rel("linked", "https://example.invalid/figure.png", external=True)
                         + image_rel("lost", "media/lost.png"))
        with unittest.mock.patch("urllib.request.urlopen", side_effect=AssertionError("fetched")):
            prose, meta = self.export(body, media={}, relationships=relationships)
        self.assertEqual(prose, "Linked: [Image linked: Remote]\n\nLinked bare: [Image linked]\n\n"
                                "No relationship: [Image missing: Lost]\n\nNo part: [Image missing]\n")
        self.assertIn(MISSING_IMAGE_NOTE, meta["warnings"])
        self.assertNotIn(UNSUPPORTED_DRAWING, meta["warnings"])

    def test_an_svg_picture_shows_its_png_copy_once(self) -> None:
        prose, meta = self.export(anchored("", figure(descr="Vector", svg="svg")),
                                  media={"image1.png": PNG, "image2.svg": "svg bytes"},
                                  relationships=image_rel("rId5", "media/image1.png") + image_rel("svg", "media/image2.svg"))
        self.assertEqual(prose, f"[Image {short_hash(PNG)}: Vector]\n")
        self.assertEqual(len(meta["images"]), 2, "both copies are still recorded")

    def test_several_pictures_in_one_wrapper_join_with_a_space(self) -> None:
        wrapped = (f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="wps">'
                   f'{figure(descr="One")}{figure("rId6", "Two")}</mc:Choice>'
                   f'<mc:Fallback>{vml_picture("rId5")}</mc:Fallback></mc:AlternateContent>')
        prose, meta = self.export(anchored("Pair: ", wrapped), media={"image1.png": PNG, "image2.jpg": JPEG},
                                  relationships=image_rel("rId5", "media/image1.png") + image_rel("rId6", "media/image2.jpg"))
        self.assertEqual(prose, f"Pair: [Image {short_hash(PNG)}: One] [Image {short_hash(JPEG)}: Two]\n")
        self.assertNotIn("Unsupported AlternateContent: content is not rendered in prose; inspect the DOCX in Word.",
                         meta["warnings"])

    def test_picture_runs_in_alternate_content_show_their_lines_without_warnings(self) -> None:
        wrapped = (f'<w:p>{run("Before ")}<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="wps">'
                   f'<w:r><w:rPr><w:noProof/></w:rPr>{figure(descr="One")}</w:r>{in_run(figure("rId6", "Two"))}'
                   f'</mc:Choice><mc:Fallback>{in_run(vml_picture("rId5"))}</mc:Fallback></mc:AlternateContent>'
                   f'{run(" after.")}</w:p>')
        prose, meta = self.export(wrapped, media={"image1.png": PNG, "image2.jpg": JPEG},
                                  relationships=image_rel("rId5", "media/image1.png") + image_rel("rId6", "media/image2.jpg"))
        self.assertEqual(prose, f"Before [Image {short_hash(PNG)}: One] [Image {short_hash(JPEG)}: Two] after.\n")
        self.assertEqual([w for w in meta["warnings"] if "Unsupported" in w], [])
        # Run properties on a picture-only run are still audited (e.g. hidden text).
        vanished = (f'<w:p><mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="wps">'
                    f'<w:r><w:rPr><w:vanish/></w:rPr>{figure(descr="One")}</w:r></mc:Choice>'
                    f'<mc:Fallback>{in_run(vml_picture("rId5"))}</mc:Fallback></mc:AlternateContent></w:p>')
        _, meta = self.export(vanished)
        self.assertIn("Hidden text is included; visibility formatting is not applied.", meta["warnings"])
        # A run mixing text with a picture is not picture-only and keeps its placeholder.
        mixed = (f'<w:p><mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="wps">'
                 f'<w:r><w:t>Caption</w:t>{figure(descr="One")}</w:r></mc:Choice>'
                 f'<mc:Fallback>{in_run(vml_picture("rId5"))}</mc:Fallback></mc:AlternateContent></w:p>')
        prose, meta = self.export(mixed)
        self.assertEqual(prose, "[Unsupported AlternateContent]\n")
        self.assertIn("Unsupported AlternateContent: content is not rendered in prose; inspect the DOCX in Word.",
                      meta["warnings"])
        # Non-picture runs in mc:AlternateContent (such as a chart run) keep their existing audit warnings.
        chart_xml = ('<w:drawing><wp:inline xmlns:wp="' + WP + '"><a:graphic xmlns:a="' + A + '">'
                     '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
                     '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="chart"/>'
                     '</a:graphicData></a:graphic></wp:inline></w:drawing>')
        chart_alt = (f'<w:p><mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="c14">{in_run(chart_xml)}'
                     f'</mc:Choice><mc:Fallback>{in_run(vml_picture("rId5"))}</mc:Fallback></mc:AlternateContent></w:p>')
        chart_part = ('<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">'
                      '<c:chart><c:title><c:tx><c:rich><a:p xmlns:a="' + A + '"><a:r><a:t>Sales</a:t></a:r></a:p>'
                      '</c:rich></c:tx></c:title></c:chart></c:chartSpace>')
        _, meta = self.export(chart_alt, extra={"word/charts/chart1.xml": chart_part},
                              relationships=image_rel("rId5", "media/image1.png")
                              + f'<Relationship Id="chart" Type="{R}/chart" Target="charts/chart1.xml"/>')
        self.assertIn("Unsupported XML construct AlternateContent; content may be omitted or approximate.",
                      meta["warnings"])

    def test_hidden_and_deleted_pictures_show_nothing(self) -> None:
        deleted = f'<w:p>{run("Kept.")}<w:del w:id="1" w:author="A">{in_run(figure(descr="Gone"))}</w:del></w:p>'
        # A picture in the result of a field nested in another field's code, which Word never shows.
        hidden = (f'<w:p>{run("Field ")}<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                  '<w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r>'
                  '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> QUOTE x </w:instrText></w:r>'
                  f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>{in_run(figure(descr="Code"))}'
                  '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                  '<w:r><w:instrText xml:space="preserve"> = 1 "a" "b" </w:instrText></w:r>'
                  f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>{run("result")}'
                  '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')
        prose, _ = self.export(deleted + hidden)
        self.assertEqual(prose, "Kept.\n\nField result\n")

    def test_an_unselected_copy_still_shows_its_picture_but_records_it_once(self) -> None:
        choice = anchored("Choice: ", figure(descr="Chosen"))
        fallback = anchored("Fallback: ", figure("rId6", "Other"))
        body = (paragraph("Before.") + f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="wps">{choice}'
                f'</mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>')
        prose, meta = self.export(body, media={"image1.png": PNG, "image2.jpg": JPEG},
                                  relationships=image_rel("rId5", "media/image1.png") + image_rel("rId6", "media/image2.jpg"))
        self.assertEqual(prose, f"Before.\n\nChoice: [Image {short_hash(PNG)}: Chosen]\n\nFallback: [Image {short_hash(JPEG)}: Other]\n")
        self.assertEqual([image.get("alt") for image in meta["images"]], ["Chosen"])

    # Diffs

    def test_a_swapped_picture_changes_one_line_and_word_diff_marks_only_the_hash(self) -> None:
        body = (paragraph("Intro.") + anchored("Figure 1: ", figure(descr="Costs over time."))
                + paragraph("Outro."))
        old = self.extraction(body, name="old.docx").prose
        new = self.extraction(body, media={"image1.png": "a different picture"}, name="new.docx").prose
        self.assertEqual(sum(a != b for a, b in zip(old.splitlines(), new.splitlines(), strict=True)), 1)
        marked = [line for line in prose_diff(old, new, marks=True) if "[-" in line or "{+" in line]
        self.assertEqual(marked, [f"~ Figure 1: [Image [-{short_hash(PNG)}-]{{+{short_hash('a different picture')}+}}: "
                                  "Costs over time.]"])

    def test_an_alt_text_edit_changes_one_line_and_word_diff_marks_only_the_words(self) -> None:
        old = self.extraction(anchored("Figure 2: ", figure(descr="Costs over time.")), name="old.docx").prose
        new = self.extraction(anchored("Figure 2: ", figure(descr="Costs by year.")), name="new.docx").prose
        marked = [line for line in prose_diff(old, new, marks=True) if "[-" in line or "{+" in line]
        self.assertEqual(marked, [f"~ Figure 2: [Image {short_hash(PNG)}: Costs [-over time-]{{+by year+}}.]"])

    def test_renamed_media_and_renumbered_relationships_give_identical_companions(self) -> None:
        body = anchored("Figure: ", figure(descr="Same"))
        first = self.extraction(body, name="first.docx").outputs()
        renamed = self.extraction(body.replace("rId5", "rId12"), media={"image7.png": PNG},
                                  relationships=image_rel("rId12", "media/image7.png"), name="renamed.docx").outputs()
        self.assertEqual(first, renamed)

    # Unchanged constructs

    def test_other_drawings_keep_their_placeholders_and_warnings(self) -> None:
        """Pinned from the release before picture lines: these companions must not change."""
        shape = (f'<wps:wsp xmlns:wps="{WPS}"><wps:cNvSpPr/><wps:spPr><a:prstGeom prst="rect"><a:avLst/>'
                 '</a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp>')
        group = (f'<wpg:wgp xmlns:wpg="{WPG}"><wpg:cNvGrpSpPr/><wpg:grpSpPr/>{pic()}{pic()}</wpg:wgp>')
        cases = {
            "group": (anchored("Group:", figure(content=group)), PINNED["group"]),
            "boxed": (anchored("Boxed:", modern_text_box(paragraph("Grouped box."), picture=True)), PINNED["boxed"]),
            "mixed": (anchored("Mixed:", figure(content=pic() + shape)), PINNED["mixed"]),
        }
        for name, (body, digests) in cases.items():
            with self.subTest(name):
                outputs = self.extraction(body, name=f"{name}.docx").outputs()
                self.assertEqual({key: hashlib.sha256(value).hexdigest() for key, value in outputs.items()}, digests,
                                 outputs[".prose.md"].decode("utf-8")
                                 + "\n".join(json.loads(outputs[".meta.json"])["warnings"]))
                self.assertIn(b"[Unsupported ", outputs[".prose.md"])

    def test_documents_without_pictures_are_unchanged(self) -> None:
        body = (paragraph("Plain prose. Two sentences.") + table(cell(paragraph("A")) + cell(paragraph("B")))
                + anchored("Boxed:", modern_text_box(paragraph("Inside.")))
                + '<w:p><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
                  '<m:r><m:t>x=1</m:t></m:r></m:oMath></w:p>')
        outputs = self.extraction(body, media={}, relationships="").outputs()
        self.assertEqual({key: hashlib.sha256(value).hexdigest() for key, value in outputs.items()}, PINNED["plain"])


W10 = "urn:schemas-microsoft-com:office:word"
# The picture shape type Word writes before a document's first VML picture (o:spt 75), with its
# usual presentation children.
PICTURE_TYPE = (f'<v:shapetype xmlns:v="{V}" xmlns:o="{VML_O}" id="_x0000_t75" coordsize="21600,21600" o:spt="75" '
                'o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:stroke joinstyle="miter"/>'
                '<v:formulas><v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/></v:formulas>'
                '<v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/><o:lock v:ext="edit" aspectratio="t"/>'
                '</v:shapetype>')
UNSUPPORTED_PICT = "Unsupported pict: content is not rendered in prose; inspect the DOCX in Word."


def vml_shape(rid: str = "rId5", alt: str | None = None, *, content: str = "", imagedata: str = "",
              relid: bool = False, tag: str = "shape") -> str:
    """A VML shape as Word writes a picture: presentation ``content``, then its v:imagedata (by
    r:id, or by o:relid), with extra imagedata attributes in ``imagedata``."""
    alt_attr = "" if alt is None else f' alt="{quoted(alt)}"'
    ref = f'o:relid="{rid}"' if relid else f'r:id="{rid}"'
    return (f'<v:{tag} xmlns:v="{V}" xmlns:o="{VML_O}" id="Picture 1" type="#_x0000_t75"{alt_attr} '
            f'style="width:72pt;height:72pt">{content}<v:imagedata {ref} o:title=""{imagedata}/></v:{tag}>')


def vml(*shapes: str, shapetype: bool = True) -> str:
    """A w:pict holding Word's picture shape type and ``shapes`` (one default picture if none)."""
    return "<w:pict>" + (PICTURE_TYPE if shapetype else "") + "".join(shapes or (vml_shape(),)) + "</w:pict>"


# The forms that keep their placeholder (or existing rendering) and warnings (#134).
IMAGE_FILL = f'<v:fill xmlns:o="{VML_O}" r:id="rId5" o:title="" type="frame"/>'
NOT_PICTURES: dict[str, str] = {
    "wordart": anchored("WordArt:", vml_wordart("SALE")),
    "text box": anchored("Boxed:", vml_text_box(paragraph("Legacy box."))),
    "group": anchored("Group:", f'<w:pict><v:group xmlns:v="{V}" style="width:72pt;height:72pt" coordsize="21600,21600">'
                                f'{vml_shape()}</v:group></w:pict>'),
    "rect": anchored("Rect:", f'<w:pict><v:rect xmlns:v="{V}" style="width:72pt;height:72pt">{IMAGE_FILL}</v:rect></w:pict>'),
    "oval": anchored("Oval:", vml(vml_shape(tag="oval"))),
    "image fill": anchored("Filled:", vml(f'<v:shape xmlns:v="{V}" type="#_x0000_t75" style="width:72pt">{IMAGE_FILL}</v:shape>')),
    "fill and imagedata": anchored("Both:", vml(vml_shape(content=IMAGE_FILL))),
    "two imagedata": anchored("Twice:", vml(vml_shape(content='<v:imagedata r:id="rId5"/>'))),
    "no reference": anchored("Bare:", vml(f'<v:shape xmlns:v="{V}" style="width:72pt"><v:imagedata o:title="x" '
                                          f'xmlns:o="{VML_O}"/></v:shape>')),
    "mixed with wordart": anchored("Mixed:", vml_wordart("SALE").replace("</w:pict>", vml_shape() + "</w:pict>")),
    "mixed with a rect": anchored("Mixed:", vml(vml_shape(), f'<v:rect xmlns:v="{V}" style="width:72pt"/>')),
    "mixed with a text box": anchored("Mixed:", vml_text_box(paragraph("Box.")).replace("</w:pict>", vml_shape() + "</w:pict>")),
    "textbox child": anchored("Shape box:", vml(vml_shape(content='<v:textbox><w:txbxContent><w:p/></w:txbxContent></v:textbox>'))),
    "ole preview": anchored("Object:", ole_object("rId5").replace("/>", '><v:imagedata r:id="rId5"/></v:shape>', 1)),
    "text in a picture run": (f'<w:p><mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="v">'
                              f'<w:r><w:t>Caption</w:t>{vml()}</w:r></mc:Choice>'
                              f'<mc:Fallback>{in_run(vml())}</mc:Fallback></mc:AlternateContent></w:p>'),
}


class VmlPictureLineTests(PictureCase):
    """Legacy VML pictures (w:pict, v:shape, v:imagedata) as [Image …] lines (issue #134)."""

    def assert_no_unsupported(self, meta: dict[str, Any]) -> None:
        self.assertEqual([warning for warning in meta["warnings"] if "Unsupported" in warning], [])

    def test_the_issue_reproductions_show_their_hash_and_label(self) -> None:
        line = f"Figure 1:[Image {short_hash(PNG)}: A red fox]\n"
        for shapetype in (False, True):
            with self.subTest(shapetype=shapetype):
                prose, meta = self.export(anchored("Figure 1:", vml(vml_shape(alt="A red fox"), shapetype=shapetype)))
                self.assertEqual(prose, line)
                self.assert_no_unsupported(meta)
                self.assertIn(IMAGE_ALT_NOTE, meta["warnings"])
                prose, meta = self.export(anchored("Figure 1:", vml(shapetype=shapetype)))
                self.assertEqual(prose, f"Figure 1:[Image {short_hash(PNG)}]\n")
                self.assert_no_unsupported(meta)
                self.assertIn(IMAGE_NOTE, meta["warnings"])
        # The shared test helper's shape, with no shape type and no o:title.
        prose, meta = self.export(anchored("Legacy:", vml_picture("rId5")))
        self.assertEqual(prose, f"Legacy:[Image {short_hash(PNG)}]\n")
        self.assert_no_unsupported(meta)

    def test_presentation_children_and_o_relid_are_pictures_too(self) -> None:
        content = (f'<v:stroke joinstyle="miter"/><v:path o:extrusionok="f"/><v:formulas><v:f eqn="val #0"/></v:formulas>'
                   f'<v:shadow on="t" color="gray"/><o:lock v:ext="edit" aspectratio="t"/>'
                   f'<w10:wrap xmlns:w10="{W10}" type="square"/><w10:anchorlock xmlns:w10="{W10}"/><v:fill color="white"/>')
        for relid in (False, True):
            with self.subTest(relid=relid):
                prose, meta = self.export(anchored("Styled:", vml(vml_shape(alt="Styled", content=content, relid=relid))))
                self.assertEqual(prose, f"Styled:[Image {short_hash(PNG)}: Styled]\n")
                self.assert_no_unsupported(meta)

    def test_a_header_watermark_shows_its_picture(self) -> None:
        watermark = vml(vml_shape("rId1", content=f'<w10:wrap xmlns:w10="{W10}" anchorx="margin" anchory="margin"/>',
                                  imagedata=' gain="19661f" blacklevel="22938f"')
                        .replace('id="Picture 1"', 'id="WordPictureWatermark1" o:spid="_x0000_s2049"')
                        .replace("width:72pt;height:72pt", "position:absolute;margin-left:0;margin-top:0;width:451pt;"
                                 "height:300pt;z-index:-251657216;mso-position-horizontal:center;"
                                 "mso-position-horizontal-relative:margin;mso-position-vertical:center;"
                                 "mso-position-vertical-relative:margin"))
        header = (f'<w:hdr xmlns:w="{W}" xmlns:r="{R}"><w:sdt><w:sdtPr><w:id w:val="1"/><w:docPartObj>'
                  '<w:docPartGallery w:val="Watermarks"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>'
                  f'<w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr><w:r><w:rPr><w:noProof/></w:rPr>{watermark}</w:r></w:p>'
                  '</w:sdtContent></w:sdt></w:hdr>')
        body = paragraph("Body.") + '<w:sectPr><w:headerReference w:type="default" r:id="headerRef"/></w:sectPr>'
        prose, meta = self.export(body, extra={
            "word/header1.xml": header,
            "word/_rels/header1.xml.rels": f'<Relationships xmlns="{PKG_R}">{image_rel("rId1", "media/image1.png")}</Relationships>',
        }, relationships=f'<Relationship Id="headerRef" Type="{R}/header" Target="header1.xml"/>')
        self.assertEqual(prose, f"[Header]\n\n[Image {short_hash(PNG)}]\n\n[/Header]\n\nBody.\n")
        self.assert_no_unsupported(meta)
        self.assertEqual(meta["images"], [{"part": "header", "sha256": hashlib.sha256(PNG.encode()).hexdigest(),
                                           "bytes": len(PNG)}])

    def test_pictures_in_cells_footnotes_and_text_boxes(self) -> None:
        line = f"[Image {short_hash(PNG)}: Logo]"
        footnotes = (f'<w:footnotes xmlns:w="{W}" xmlns:r="{R}"><w:footnote w:id="1">'
                     f'{anchored("Note ", vml(vml_shape(alt="Logo")))}</w:footnote></w:footnotes>')
        body = (table(cell(paragraph("Region")) + cell(anchored("", vml(vml_shape(alt="Logo")))))
                + anchored("Boxed:", modern_text_box(anchored("In box ", vml(vml_shape(alt="Logo")))))
                + anchored("Legacy boxed:", vml_text_box(anchored("In legacy box ", vml(vml_shape(alt="Logo")))))
                + '<w:p><w:r><w:t>Noted.</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>')
        rels = image_rel("rId5", "media/image1.png")
        prose, meta = self.export(body, extra={
            "word/footnotes.xml": footnotes,
            "word/_rels/footnotes.xml.rels": f'<Relationships xmlns="{PKG_R}">{rels}</Relationships>',
        }, relationships=rels + FOOTNOTES_REL)
        self.assertIn(f"[Table]\n\n| Region | {line} |\n\n[/Table]", prose)
        self.assertIn(f"[Text box]\n\nIn box {line}\n\n[/Text box]", prose)
        self.assertIn(f"[Text box]\n\nIn legacy box {line}\n\n[/Text box]", prose)
        self.assertIn(f"[Footnote]\n\nNote {line}\n\n[/Footnote]", prose)
        self.assertNotIn("Unsupported", prose)
        self.assertNotIn(UNSUPPORTED_PICT, meta["warnings"])
        self.assertEqual(len(meta["images"]), 4)

    def test_linked_and_missing_pictures(self) -> None:
        body = (anchored("Linked: ", vml(vml_shape("linked", "Remote")))
                + anchored("Linked bare: ", vml(vml_shape("linked")))
                + anchored("No relationship: ", vml(vml_shape("nowhere", "Lost")))
                + anchored("No part: ", vml(vml_shape("lost"))))
        relationships = (image_rel("linked", "https://example.invalid/figure.png", external=True)
                         + image_rel("lost", "media/lost.png"))
        with unittest.mock.patch("urllib.request.urlopen", side_effect=AssertionError("fetched")):
            prose, meta = self.export(body, media={}, relationships=relationships)
        self.assertEqual(prose, "Linked: [Image linked: Remote]\n\nLinked bare: [Image linked]\n\n"
                                "No relationship: [Image missing: Lost]\n\nNo part: [Image missing]\n")
        self.assertIn(MISSING_IMAGE_NOTE, meta["warnings"])
        self.assert_no_unsupported(meta)

    def test_several_pictures_in_one_pict_join_with_a_space_in_document_order(self) -> None:
        body = anchored("Pair: ", vml(vml_shape("rId6", "Two"), PICTURE_TYPE, vml_shape(alt="One")))
        prose, meta = self.export(body, media={"image1.png": PNG, "image2.jpg": JPEG},
                                  relationships=image_rel("rId5", "media/image1.png") + image_rel("rId6", "media/image2.jpg"))
        self.assertEqual(prose, f"Pair: [Image {short_hash(JPEG)}: Two] [Image {short_hash(PNG)}: One]\n")
        self.assert_no_unsupported(meta)
        self.assertEqual([image["alt"] for image in meta["images"]], ["Two", "One"])

    def test_alternate_content_with_vml_pictures(self) -> None:
        # Only a fallback copy (no mc:Choice): it is the chosen copy.
        fallback_only = (f'<w:p>{run("Before ")}<mc:AlternateContent xmlns:mc="{MC}"><mc:Fallback>'
                         f'<w:r><w:rPr><w:noProof/></w:rPr>{vml(vml_shape(alt="Old"))}</w:r>'
                         f'</mc:Fallback></mc:AlternateContent>{run(" after.")}</w:p>')
        prose, meta = self.export(fallback_only)
        self.assertEqual(prose, f"Before [Image {short_hash(PNG)}: Old] after.\n")
        self.assert_no_unsupported(meta)
        # A chosen copy holding a w:pict directly, and one mixing VML and DrawingML picture runs.
        direct = (f'<w:p><mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="v">{vml(vml_shape(alt="Direct"))}'
                  f'</mc:Choice><mc:Fallback>{figure(descr="Unused")}</mc:Fallback></mc:AlternateContent></w:p>')
        prose, meta = self.export(direct)
        self.assertEqual(prose, f"[Image {short_hash(PNG)}: Direct]\n")
        self.assert_no_unsupported(meta)
        both = (f'<w:p><mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="wps">{in_run(figure(descr="One"))}'
                f'{in_run(vml(vml_shape("rId6", "Two")))}</mc:Choice><mc:Fallback>{in_run(vml())}</mc:Fallback>'
                '</mc:AlternateContent></w:p>')
        prose, meta = self.export(both, media={"image1.png": PNG, "image2.jpg": JPEG},
                                  relationships=image_rel("rId5", "media/image1.png") + image_rel("rId6", "media/image2.jpg"))
        self.assertEqual(prose, f"[Image {short_hash(PNG)}: One] [Image {short_hash(JPEG)}: Two]\n")
        self.assert_no_unsupported(meta)

    def test_an_unselected_copy_still_shows_its_vml_picture_but_records_it_once(self) -> None:
        body = (paragraph("Before.") + f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="wps">'
                f'{anchored("Choice: ", figure(descr="Chosen"))}</mc:Choice><mc:Fallback>'
                f'{anchored("Fallback: ", vml(vml_shape("rId6", "Other")))}</mc:Fallback></mc:AlternateContent>')
        prose, meta = self.export(body, media={"image1.png": PNG, "image2.jpg": JPEG},
                                  relationships=image_rel("rId5", "media/image1.png") + image_rel("rId6", "media/image2.jpg"))
        self.assertEqual(prose, f"Before.\n\nChoice: [Image {short_hash(PNG)}: Chosen]\n\n"
                                f"Fallback: [Image {short_hash(JPEG)}: Other]\n")
        self.assertEqual([image.get("alt") for image in meta["images"]], ["Chosen"])

    def test_hidden_and_deleted_pictures_show_nothing(self) -> None:
        picture = in_run(vml(vml_shape(alt="Gone")))
        deleted = f'<w:p>{run("Kept.")}<w:del w:id="1" w:author="A">{picture}</w:del></w:p>'
        nested = (f'<w:p>{run("Field ")}<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                  '<w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r>'
                  '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> QUOTE x </w:instrText></w:r>'
                  f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>{picture}'
                  '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                  '<w:r><w:instrText xml:space="preserve"> = 1 "a" "b" </w:instrText></w:r>'
                  f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>{run("result")}'
                  '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')
        simple = (f'<w:p>{run("Simple ")}<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                  '<w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r>'
                  f'<w:fldSimple w:instr=" QUOTE x ">{picture}</w:fldSimple>'
                  '<w:r><w:instrText xml:space="preserve"> = 1 "a" "b" </w:instrText></w:r>'
                  f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>{run("shown")}'
                  '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')
        prose, _ = self.export(deleted + nested + simple)
        self.assertEqual(prose, "Kept.\n\nField result\n\nSimple shown\n")

    def test_a_swapped_picture_changes_one_line_and_word_diff_marks_only_the_hash(self) -> None:
        body = paragraph("Intro.") + anchored("Figure 1: ", vml(vml_shape(alt="Costs over time."))) + paragraph("Outro.")
        old = self.extraction(body, name="old.docx").prose
        new = self.extraction(body, media={"image1.png": "a different picture"}, name="new.docx").prose
        self.assertEqual(sum(a != b for a, b in zip(old.splitlines(), new.splitlines(), strict=True)), 1)
        marked = [line for line in prose_diff(old, new, marks=True) if "[-" in line or "{+" in line]
        self.assertEqual(marked, [f"~ Figure 1: [Image [-{short_hash(PNG)}-]{{+{short_hash('a different picture')}+}}: "
                                  "Costs over time.]"])

    def test_an_alt_text_edit_changes_one_line_and_word_diff_marks_only_the_words(self) -> None:
        old = self.extraction(anchored("Figure 2: ", vml(vml_shape(alt="Costs over time."))), name="old.docx").prose
        new = self.extraction(anchored("Figure 2: ", vml(vml_shape(alt="Costs by year."))), name="new.docx").prose
        self.assertEqual(sum(a != b for a, b in zip(old.splitlines(), new.splitlines(), strict=True)), 1)
        marked = [line for line in prose_diff(old, new, marks=True) if "[-" in line or "{+" in line]
        self.assertEqual(marked, [f"~ Figure 2: [Image {short_hash(PNG)}: Costs [-over time-]{{+by year+}}.]"])

    def test_the_pinned_vml_picture_now_shows_its_line(self) -> None:
        """The ``vml`` companions PictureLineTests pinned before picture lines, re-pinned on purpose:
        only its placeholder became a picture line and its VML warnings left the metadata."""
        outputs = self.extraction(anchored("Legacy:", vml_picture("rId5")), name="vml.docx").outputs()
        self.assertEqual(outputs[".prose.md"], f"Legacy:[Image {short_hash(PNG)}]\n".encode())
        self.assertEqual({key: hashlib.sha256(value).hexdigest() for key, value in outputs.items()}, PINNED["vml"])

    def test_image_metadata_is_unchanged(self) -> None:
        """``images`` is byte-identical to 7dbc9d4 (before VML picture lines) for VML pictures."""
        body = (anchored("Plain:", vml(vml_shape(alt="A red fox"), shapetype=False))
                + anchored("Word:", vml(vml_shape("rId6", "Second", relid=True)))
                + anchored("Pair:", vml(vml_shape(alt="One"), vml_shape("rId6")))
                + anchored("Linked:", vml(vml_shape("linked", "Remote")))
                + anchored("Missing:", vml(vml_shape("nowhere"))))
        _, meta = self.export(body, media={"image1.png": PNG, "image2.jpg": JPEG},
                              relationships=image_rel("rId5", "media/image1.png") + image_rel("rId6", "media/image2.jpg")
                              + image_rel("linked", "https://example.invalid/figure.png", external=True))
        self.assertEqual(hashlib.sha256(json.dumps(meta["images"], sort_keys=True).encode()).hexdigest(),
                         PINNED_VML_IMAGES, meta["images"])

    def test_other_vml_keeps_its_placeholders_and_warnings(self) -> None:
        """Pinned from 7dbc9d4, before VML picture lines: these companions must not change."""
        for name, body in NOT_PICTURES.items():
            with self.subTest(name):
                outputs = self.extraction(body, name="other.docx").outputs()
                prose = outputs[".prose.md"].decode("utf-8")
                warnings = json.loads(outputs[".meta.json"])["warnings"]
                self.assertEqual({key: hashlib.sha256(value).hexdigest() for key, value in outputs.items()},
                                 PINNED_NOT_PICTURES[name], prose + "\n".join(warnings))
                self.assertNotIn("[Image ", prose)



SHAPE_NOTE = ("Shapes without text are shown as [Shape] lines with their alt text; "
              "their kind, size, position and formatting are not compared.")
SHAPE_STYLE = ('<wps:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1">'
               '<a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>'
               '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></wps:style>')


def wps_shape(geometry: str = "rect", *, connector: bool = False, content: str = "") -> str:
    """A DrawingML shape without text (wps:wsp) as Word writes it: a rectangle, or a straight
    arrow connector (wps:cNvCnPr, a line end), with its spPr, style and bodyPr; ``content`` goes
    before the bodyPr."""
    props = "<wps:cNvCnPr/>" if connector else "<wps:cNvSpPr/>"
    line = '<a:ln w="9525"><a:tailEnd type="triangle"/></a:ln>' if connector else '<a:noFill/><a:ln w="9525"/>'
    return (f'<wps:wsp xmlns:wps="{WPS}">{props}<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/>'
            f'</a:xfrm><a:prstGeom prst="{geometry}"><a:avLst/></a:prstGeom>{line}</wps:spPr>{SHAPE_STYLE}'
            f'{content}<wps:bodyPr rot="0" vert="horz" anchor="ctr"/></wps:wsp>')


def shape(content: str | None = None, descr: str | None = None, title: str | None = None, *,
          floating: bool = False) -> str:
    """A w:drawing holding one DrawingML shape without text (``content``, a rectangle by default)."""
    drawn = figure(content=wps_shape() if content is None else content, descr=descr, title=title, floating=floating)
    return drawn.replace(f'uri="{PIC}"', f'uri="{WPS}"')


def vml_rect(alt: str | None = None, *, tag: str = "rect", attributes: str = "", content: str = "") -> str:
    """A legacy VML shape without text (v:rect by default) with Word's usual presentation children."""
    alt_attr = "" if alt is None else f' alt="{quoted(alt)}"'
    return (f'<v:{tag} xmlns:v="{V}" xmlns:o="{VML_O}" xmlns:w10="{W10}" id="Rectangle 1"{alt_attr} '
            f'style="position:absolute;width:72pt;height:72pt" fillcolor="#4472c4"{attributes}>'
            f'<v:stroke joinstyle="miter"/>{content}<w10:wrap type="square"/></v:{tag}>')


# Word's horizontal line (Borders > Horizontal Line, or a pasted <hr>).
VML_HR = (f'<w:pict><v:rect xmlns:v="{V}" xmlns:o="{VML_O}" id="_x0000_i1025" style="width:0;height:1.5pt" '
          'o:hralign="center" o:hrstd="t" o:hr="t" fillcolor="#a0a0a0" stroked="f"/></w:pict>')
VML_LINE = (f'<w:pict><v:line xmlns:v="{V}" xmlns:o="{VML_O}" id="Line 1" style="position:absolute;z-index:1" '
            'from="0,0" to="100pt,0" strokeweight="1pt"><v:stroke endarrow="block"/></v:line></w:pict>')
PASTED_URL = "https://example.com/a.png"


def pasted_image_placeholder() -> str:
    """The empty rectangle Word inserts for an image it could not fetch while pasting, with the
    image URL as alt text: a DrawingML choice with a VML fallback."""
    return (f'<mc:AlternateContent xmlns:mc="{MC}" xmlns:wps="{WPS}"><mc:Choice Requires="wps">'
            f'{shape(descr=PASTED_URL)}</mc:Choice><mc:Fallback><w:pict>{vml_rect(PASTED_URL)}</w:pict>'
            '</mc:Fallback></mc:AlternateContent>')


def leading(shape: str, text: str) -> str:
    """A paragraph whose first run holds a floating ``shape``, where Word and LibreOffice write
    the anchor of a floating shape, then its own text."""
    return f"<w:p><w:r>{shape}</w:r>{run(text)}</w:p>"


# The four shapes of the issue (#176), each in its own paragraph: inline ones after the text,
# floating ones (an anchored arrow, a VML line) first.
FOUR_SHAPES = {
    "pasted image placeholder": (anchored("Pasted:", pasted_image_placeholder()), f"Pasted:[Shape: {PASTED_URL}]\n"),
    "anchored arrow": (leading(shape(wps_shape("straightConnector1", connector=True), floating=True), " Arrow."),
                       "[Shape] Arrow.\n"),
    "horizontal line": (anchored("Rule:", VML_HR), "Rule:[Shape]\n"),
    "line": (leading(VML_LINE, " Line."), "[Shape] Line.\n"),
}
WPC = "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"
# Ink as Word writes it (a w14:contentPart pointing at an ink part), here with no part behind it.
INK = ('<w14:contentPart xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" bwMode="auto" r:id="rId8">'
       '<w14:nvContentPartPr><w14:cNvContentPartPr/></w14:nvContentPartPr></w14:contentPart>')
TEXT_BOX_SHAPE = wps_shape(content=f'<wps:txbx><w:txbxContent>{paragraph("Boxed.")}</w:txbxContent></wps:txbx>')
# Shapes and drawings that keep their placeholder and warnings: pinned at 3a04edd, before shape lines.
NOT_SHAPES: dict[str, str] = {
    "group with a text box": anchored("Group:", shape(f'<wpg:wgp xmlns:wpg="{WPG}"><wpg:cNvGrpSpPr/><wpg:grpSpPr/>'
                                                      f'{wps_shape()}{TEXT_BOX_SHAPE}</wpg:wgp>').replace(
                                                          f'uri="{WPS}"', f'uri="{WPG}"')),
    "shape and picture": anchored("Mixed:", shape(wps_shape() + pic())),
    "group of two shapes": anchored("Pair:", shape(f'<wpg:wgp xmlns:wpg="{WPG}"><wpg:cNvGrpSpPr/><wpg:grpSpPr/>'
                                                   f'{wps_shape()}{wps_shape("ellipse")}</wpg:wgp>').replace(
                                                       f'uri="{WPS}"', f'uri="{WPG}"')),
    "wordart": anchored("WordArt:", vml_wordart("SALE")),
    "text box shape": anchored("Boxed:", shape(TEXT_BOX_SHAPE)),
    "picture fill": anchored("Filled:", shape(wps_shape(content="").replace(
        "<a:noFill/>", '<a:blipFill><a:blip r:embed="rId5"/></a:blipFill>'))),
    "linked text box": anchored("Linked:", shape(wps_shape(content='<wps:linkedTxbx id="1" seq="1"/>'))),
    "vml group": anchored("Group:", f'<w:pict><v:group xmlns:v="{V}" style="width:72pt;height:72pt" '
                                    f'coordsize="21600,21600">{vml_rect()}{vml_rect(tag="oval")}</v:group></w:pict>'),
    "vml text box": anchored("Boxed:", "<w:pict>" + vml_rect(content='<v:textbox><w:txbxContent><w:p/>'
                                                                       '</w:txbxContent></v:textbox>') + "</w:pict>"),
    "vml image fill": anchored("Filled:", "<w:pict>" + vml_rect(content=IMAGE_FILL) + "</w:pict>"),
    "vml shape and picture": anchored("Mixed:", vml(vml_shape(), vml_rect())),
    "vml ink": anchored("Ink:", "<w:pict>" + vml_rect(content='<o:ink i="AAAA" annotation="t"/>') + "</w:pict>"),
    "activex control": anchored("Control:", f'<w:object>{vml_rect(tag="shape")}<w:control r:id="rId9" '
                                            'w:name="TextBox1" w:shapeid="Rectangle 1"/></w:object>'),
    "pict with a control": anchored("Control:", f'<w:pict>{vml_rect(tag="shape")}<w:control r:id="rId9" '
                                                'w:name="TextBox1" w:shapeid="Rectangle 1"/></w:pict>'),
    "shape and text in one run": (f'<w:p><mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="wps">'
                                  f'<w:r><w:t>Caption</w:t>{shape()}</w:r></mc:Choice>'
                                  f'<mc:Fallback>{in_run(VML_HR)}</mc:Fallback></mc:AlternateContent></w:p>'),
    "canvas": anchored("Canvas:", shape(f'<wpc:wpc xmlns:wpc="{WPC}"><wpc:bg/><wpc:whole/>{wps_shape()}</wpc:wpc>')
                       .replace(f'uri="{WPS}"', f'uri="{WPC}"')),
    "ink": anchored("Ink:", shape(INK).replace(f'uri="{WPS}"', 'uri="http://schemas.microsoft.com/office/word/2010/wordprocessingInk"')),
    "ink beside a shape": anchored("Ink:", shape(wps_shape() + INK)),
    "ink in a shape": anchored("Ink:", shape(wps_shape(content=INK))),
    "shape and picture in one copy": (f'<w:p><mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="wps">'
                                      f'{in_run(shape())}{in_run(figure())}</mc:Choice>'
                                      f'<mc:Fallback>{in_run(VML_HR)}</mc:Fallback></mc:AlternateContent></w:p>'),
}


class ShapeLineTests(PictureCase):
    """Shapes without text as [Shape: <alt text>] lines (issue #176)."""

    def assert_shape_warnings(self, meta: dict[str, Any]) -> None:
        self.assertEqual([warning for warning in meta["warnings"] if "Unsupported" in warning], [])
        self.assertEqual(meta["warnings"].count(SHAPE_NOTE), 1)

    def test_the_issue_shapes_show_a_shape_line_and_one_note(self) -> None:
        plain = self.export(paragraph("Plain."), media={}, relationships="")[1]["warnings"]
        for name, (body, line) in FOUR_SHAPES.items():
            with self.subTest(name):
                prose, meta = self.export(body, media={}, relationships="")
                self.assertEqual(prose, line)
                self.assertCountEqual(meta["warnings"], plain + [SHAPE_NOTE])
        prose, meta = self.export("".join(body for body, _ in FOUR_SHAPES.values()), media={}, relationships="")
        self.assertEqual(prose, "\n".join(line for _, line in FOUR_SHAPES.values()))
        self.assertCountEqual(meta["warnings"], plain + [SHAPE_NOTE])

    def test_inline_and_floating_shapes_and_vml_shapes_of_every_kind(self) -> None:
        for floating in (False, True):
            with self.subTest(floating=floating):
                prose, meta = self.export(anchored("Box:", shape(descr="A box", floating=floating)))
                self.assertEqual(prose, "Box:[Shape: A box]\n")
                self.assert_shape_warnings(meta)
        for tag in ("rect", "roundrect", "oval", "line", "polyline", "arc", "curve", "shape"):
            with self.subTest(tag=tag):
                content = '<v:path o:connecttype="none"/><v:formulas><v:f eqn="val #0"/></v:formulas><o:lock v:ext="edit"/>'
                prose, meta = self.export(anchored("VML:", f"<w:pict>{vml_rect('Drawn', tag=tag, content=content)}</w:pict>"))
                self.assertEqual(prose, "VML:[Shape: Drawn]\n")
                self.assert_shape_warnings(meta)

    def test_label_precedence_and_escaping(self) -> None:
        cases = {
            "description first": (shape(descr="Desc", title="Title"), "[Shape: Desc]"),
            "else the title": (shape(title="Title"), "[Shape: Title]"),
            "escaped": (shape(descr="a]b\\c"), "[Shape: a\\]b\\\\c]"),
            "whitespace-normalised": (shape(descr="  two\n words "), "[Shape: two words]"),
            "vml alt": (f"<w:pict>{vml_rect('Old  alt')}</w:pict>", "[Shape: Old alt]"),
        }
        for name, (drawn, line) in cases.items():
            with self.subTest(name):
                prose, _ = self.export(anchored("", drawn))
                self.assertEqual(prose, line + "\n")

    def test_several_shapes_in_one_wrapper_join_with_a_space_in_document_order(self) -> None:
        prose, meta = self.export(anchored("Two:", f"<w:pict>{PICTURE_TYPE}{vml_rect('One')}{vml_rect('Two', tag='oval')}</w:pict>"))
        self.assertEqual(prose, "Two:[Shape: One] [Shape: Two]\n")
        self.assert_shape_warnings(meta)
        runs = (f'<w:p>{run("Copy:")}<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="wps">'
                f'<w:r><w:rPr><w:noProof/></w:rPr>{shape(descr="One")}</w:r>{in_run(shape(descr="Two"))}'
                f'</mc:Choice><mc:Fallback>{in_run(VML_HR)}</mc:Fallback></mc:AlternateContent></w:p>')
        prose, meta = self.export(runs)
        self.assertEqual(prose, "Copy:[Shape: One] [Shape: Two]\n")
        self.assert_shape_warnings(meta)
        # Run properties on a shape-only run are still audited.
        _, meta = self.export(runs.replace("<w:noProof/>", "<w:vanish/>"))
        self.assertIn("Hidden text is included; visibility formatting is not applied.", meta["warnings"])

    def test_a_sentence_with_a_shape_in_its_middle_stays_one_line(self) -> None:
        prose, _ = self.export(f'<w:p>{run("Click")}{in_run(VML_HR)}{run(" here. Next.")}</w:p>')
        self.assertEqual(prose, "Click[Shape] here.\nNext.\n")
        prose, _ = self.export(f'<w:p>{run("See ")}{in_run(shape(descr="Fig. 2. Plan"))}{run(" here. Next.")}</w:p>')
        self.assertEqual(prose, "See [Shape: Fig. 2. Plan] here.\nNext.\n")

    def test_shapes_in_cells_headers_footnotes_and_text_boxes(self) -> None:
        footnotes = (f'<w:footnotes xmlns:w="{W}" xmlns:r="{R}"><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r>'
                     f'{run(" Note")}{in_run(VML_LINE)}</w:p></w:footnote></w:footnotes>')
        header = f'<w:hdr xmlns:w="{W}" xmlns:r="{R}">{anchored("Head", VML_HR)}</w:hdr>'
        body = (table(cell(anchored("Cell", shape(descr="In a cell"))))
                + f'<w:p>{run("Ref")}<w:r><w:footnoteReference w:id="1"/></w:r></w:p>'
                + anchored("Boxed:", modern_text_box(anchored("Inner", shape(descr="Inside")))))
        body += '<w:sectPr><w:headerReference w:type="default" r:id="hdr"/></w:sectPr>'
        prose, meta = self.export(body, extra={"word/footnotes.xml": footnotes, "word/header1.xml": header},
                                  relationships=FOOTNOTES_REL + f'<Relationship Id="hdr" Type="{R}/header" Target="header1.xml"/>')
        for line in ("Cell[Shape: In a cell]", "Note[Shape]", "Head[Shape]", "Inner[Shape: Inside]"):
            self.assertIn(line, prose)
        self.assertEqual([w for w in meta["warnings"] if "Unsupported" in w], [])
        self.assertIn(SHAPE_NOTE, meta["warnings"])

    def test_hidden_and_deleted_shapes_show_nothing(self) -> None:
        deleted = f'<w:p>{run("Kept.")}<w:del w:id="1" w:author="A">{in_run(shape(descr="Gone"))}</w:del></w:p>'
        prose, meta = self.export(deleted)
        self.assertEqual(prose, "Kept.\n")
        self.assertNotIn(SHAPE_NOTE, meta["warnings"])
        hidden = (f'<w:p>{run("Field ")}<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
                  '<w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r>'
                  '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> QUOTE x </w:instrText></w:r>'
                  f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>{in_run(VML_HR)}'
                  '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
                  '<w:r><w:instrText xml:space="preserve"> = 1 "a" "b" </w:instrText></w:r>'
                  f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>{run("result")}'
                  '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')
        prose, meta = self.export(hidden)
        self.assertEqual(prose, "Field result\n")
        self.assertNotIn(SHAPE_NOTE, meta["warnings"])
        self.assertEqual([w for w in meta["warnings"] if "Unsupported" in w], [])

    def test_an_unselected_copy_still_shows_its_shape(self) -> None:
        body = (paragraph("Before.") + f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="wps">'
                f'{anchored("Choice: ", shape(descr="Chosen"))}</mc:Choice>'
                f'<mc:Fallback>{anchored("Fallback: ", VML_HR)}</mc:Fallback></mc:AlternateContent>')
        prose, meta = self.export(body)
        self.assertEqual(prose, "Before.\n\nChoice: [Shape: Chosen]\n\nFallback: [Shape]\n")
        self.assertEqual(meta["warnings"].count(SHAPE_NOTE), 1)

    def test_a_text_box_shape_without_its_box_is_a_shape(self) -> None:
        """PictureLineTests pinned this drawing's placeholder before shape lines; it holds no text."""
        empty = drawing_text_box("").replace("<wps:txbx><w:txbxContent></w:txbxContent></wps:txbx>", "")
        prose, meta = self.export(anchored("Shape:", empty))
        self.assertEqual(prose, "Shape:[Shape]\n")
        self.assert_shape_warnings(meta)

    def test_a_shape_in_a_comment_keeps_its_warnings(self) -> None:
        """Comment text is read as raw text, with no [Shape] line, so the shape markup still warns."""
        comments = (f'<w:comments xmlns:w="{W}" xmlns:r="{R}"><w:comment w:id="1" w:author="Ada">'
                    f'{anchored("Note", shape())}</w:comment></w:comments>')
        body = (f'<w:p><w:commentRangeStart w:id="1"/>{run("Text.")}<w:commentRangeEnd w:id="1"/>'
                '<w:r><w:commentReference w:id="1"/></w:r></w:p>')
        prose, meta = self.export(body, extra={"word/comments.xml": comments}, media={},
                                  relationships=f'<Relationship Id="comments" Type="{R}/comments" Target="comments.xml"/>')
        self.assertNotIn("[Shape", prose)
        self.assertNotIn(SHAPE_NOTE, meta["warnings"])
        self.assertIn("Unsupported Word construct drawing; its semantics are not fully compared.", meta["warnings"])
        self.assertIn("Unsupported XML construct wsp; content may be omitted or approximate.", meta["warnings"])

    def test_metadata_has_no_new_keys(self) -> None:
        _, meta = self.export(paragraph("Plain."))
        _, shaped = self.export("".join(body for body, _ in FOUR_SHAPES.values()))
        self.assertEqual(sorted(shaped), sorted(meta))
        self.assertEqual({key: value for key, value in shaped.items() if key != "warnings"},
                         {key: value for key, value in meta.items() if key != "warnings"})

    def test_an_alt_text_edit_or_an_added_shape_changes_one_line(self) -> None:
        old = self.extraction(paragraph("Intro.") + anchored("Figure: ", shape(descr="Costs over time.")),
                              name="old.docx").prose
        new = self.extraction(paragraph("Intro.") + anchored("Figure: ", shape(descr="Costs by year.")),
                              name="new.docx").prose
        marked = [line for line in prose_diff(old, new, marks=True) if "[-" in line or "{+" in line]
        self.assertEqual(marked, ["~ Figure: [Shape: Costs [-over time-]{+by year+}.]"])
        added = self.extraction(paragraph("Intro.") + anchored("Figure: ", shape(descr="Costs over time.") + VML_HR),
                                name="added.docx").prose
        self.assertEqual(sum(a != b for a, b in zip(old.splitlines(), added.splitlines(), strict=True)), 1)

    def test_other_shapes_and_drawings_keep_their_placeholders_and_warnings(self) -> None:
        """Pinned from 3a04edd, before shape lines: these companions must not change."""
        for name, body in NOT_SHAPES.items():
            with self.subTest(name):
                outputs = self.extraction(body, name="other.docx").outputs()
                prose = outputs[".prose.md"].decode("utf-8")
                warnings = json.loads(outputs[".meta.json"])["warnings"]
                self.assertEqual({key: hashlib.sha256(value).hexdigest() for key, value in outputs.items()},
                                 PINNED_NOT_SHAPES[name], prose + "\n".join(warnings))
                self.assertNotIn("[Shape", prose)
                self.assertNotIn(SHAPE_NOTE, warnings)

    @unittest.skipIf(shutil.which("soffice") is None, "needs LibreOffice (soffice)")
    def test_a_libreoffice_round_trip_reviews_clean(self) -> None:
        word = self.root / "word.docx"
        make_docx(word, "".join(body for body, _ in FOUR_SHAPES.values()))
        out = self.root / "out"
        subprocess.run(["soffice", f"-env:UserInstallation={(self.root / 'profile').as_uri()}", "--headless",
                        "--convert-to", "docx", "--outdir", str(out), str(word)],
                       capture_output=True, timeout=180, check=True)
        resaved = extract(out / "word.docx")
        self.assertEqual(resaved.prose, extract(word).prose)
        env = {**os.environ, "PYTHONPATH": str(PROJECT / "src")}
        result = subprocess.run([sys.executable, "-m", "pilcrow", "review", str(word), str(out / "word.docx")],
                                capture_output=True, text=True, timeout=60, cwd=self.root, env=env)
        self.assertIn("Prose: no changes", result.stdout, result.stderr)
        self.assertNotIn("Warnings", result.stdout)
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)


# SHA-256 of each companion, produced by Pilcrow at 415642e, before picture lines; ``vml`` re-pinned
# when VML pictures got picture lines (#134).
PINNED: dict[str, dict[str, str]] = {
    "group": {
        ".prose.md": "a7f65c5ea062ea95600d65c10774431d3c72d072141ae3d6d21c1807568a0662",
        ".meta.json": "c5f2fc0538e05501dc8368727c27bf83efec7f9470891c8d4985cc83ec9267dd",
    },
    "vml": {
        ".prose.md": "813e95be2b57a19310412fd8cdbd1226239b29ac347655a22b9ca9c53d5ca40a",
        ".meta.json": "f47c8b51087389af8fb4bfdd2a2b007f0798ad1aa32218905c12d1cd6ebdd311",
    },
    "boxed": {
        ".prose.md": "709ec5ee8778065d998984c87ea2d18c0e94174025e174c4e22de9a3ab6befd6",
        ".meta.json": "f3c3b30c8edf96d9d1d08257ab15a07166225517bbc5cbfb6739e6042b346e37",
    },
    "mixed": {
        ".prose.md": "1f07be7feb865d86e12014f8990fe8a04d49648f5a3cd8eb3aff898b157b7920",
        ".meta.json": "af0b7ac4da36cf5aa0b4625136e096f21c440e5bc79f06e80c9d900eac8b6641",
    },
    "plain": {
        ".prose.md": "6a91bdd0bebbb99403fd12e50c43e7ef0f8849823aa78ff02a56621770b72ce6",
        ".meta.json": "93e098328b45fe3b9283a1927268018e18ec39b0b4bc14ad381672ec1dd7fc4d",
    },
}


# SHA-256 of each companion of NOT_PICTURES, produced by Pilcrow at 7dbc9d4 (v0.1.13), before VML
# picture lines (#134).
PINNED_NOT_PICTURES: dict[str, dict[str, str]] = {
    "wordart": {
        ".prose.md": "ef693dbfe39da8cf25776fe854dd2e7d0c1aa6ae6943cd1175b53ba8820ce601",
        ".meta.json": "c7a40af10eb93c5d75e5b4e74668b0f991896e25f262ed3cdfc0dbcd02009fad",
    },
    "text box": {
        ".prose.md": "e72637cda54360f9c0e83cb660a0ac0751017275743a63783e875d51ba682e60",
        ".meta.json": "d2b53f40d8c268ea35d30fa6bf70dfb21e977d9fd5015873dce3d77534f0bd11",
    },
    "group": {
        ".prose.md": "61b639c8e8ad443e9c9932f94090c8f589153335851a832353ac8bd5cdbf3034",
        ".meta.json": "d3c41393bc442c0041f6511cafb5197f73df39160a94de429ab665170df5d499",
    },
    "rect": {
        ".prose.md": "11fc3271b018a07f5268e77f1286135bef8bd6486dfcfbb9f294c39d9524fedb",
        ".meta.json": "05c722e208bcdaa8e532906d5c60b793cc9477ca326bd57db8a672d25c9b559a",
    },
    "oval": {
        ".prose.md": "7e3d2153c525a866ac2fb9d72b9e860801d4463cd4cd140c9067dd9ae73b8452",
        ".meta.json": "adeb64e1e0e4cab0633a297b740f7bf6abf5add42e1afad098ad45c2e278fd6f",
    },
    "image fill": {
        ".prose.md": "9528a00d692de8a16298cae1c0e6fd8feef6acf7abec009f8bcef970a3f24a03",
        ".meta.json": "3149ec3ffd09811487dd6b21a16d7426967c774d1cd1fbc871f85335eab2bd8a",
    },
    "fill and imagedata": {
        ".prose.md": "6c6d7b0264f09c2c47ec561c7120f5dd636c43906fe30e6af8126f06f1fb62e1",
        ".meta.json": "7c997365da31ab9ccf0e43c5002b2f9a8ea99e46f1a8168c3d4afb1572870d50",
    },
    "two imagedata": {
        ".prose.md": "296eae1686762c5ae795b68929f13c57cfe061508817466a7b8493c83cb3a87c",
        ".meta.json": "e1c7900eec83ac148e4d4bb529bfa504b68ab66a92c6843f64dd964382575400",
    },
    "no reference": {
        ".prose.md": "1c563fe7d0ac91e0fe20f859cbcbd03f3654de97b83ebca07c3aaa8def528007",
        ".meta.json": "64690adb1c18aec4d16f7d7f1ca160ee5ffd238975134cc56dd318c2cba78876",
    },
    "mixed with wordart": {
        ".prose.md": "64e56c2010ac167fe709c061632546deae51b956460e23662cd89ea42d61859d",
        ".meta.json": "37d3c81ba9216d9db73c54b7ba31b6ae3e399967d32cd6340274d18146bd19a2",
    },
    "mixed with a rect": {
        ".prose.md": "64e56c2010ac167fe709c061632546deae51b956460e23662cd89ea42d61859d",
        ".meta.json": "a5d029d71cd226271a25617f2a46a03734ad7a8e1b42fa29e5052a5394f1dfe5",
    },
    "mixed with a text box": {
        ".prose.md": "a396fe634377f93c8c4a4a7009bb6606332d6a4ab084c9c25ce226ca6a838e5e",
        ".meta.json": "95d925abd2f9f359e333e5acac5d7d960c265ebf611639e4c014d0eb66152e81",
    },
    "textbox child": {
        ".prose.md": "31671b7245f5334d563dcb723ac55947f631dca0a09a7b2f8990bd7cb80f0f05",
        ".meta.json": "95d925abd2f9f359e333e5acac5d7d960c265ebf611639e4c014d0eb66152e81",
    },
    "ole preview": {
        ".prose.md": "64d982f99f29de44b1c4acadb8b08e3de262ba5075baa232d80540fbd2c3e3cc",
        ".meta.json": "854dd401d26ccc3a976cc9cbd1c668a1d07a706b7133f46fb1605a0037f8ad8d",
    },
    "text in a picture run": {
        ".prose.md": "286108c755c5c12dd547be415d48c8b38585771e8ebf1661a4bdd2b0bd84b84f",
        ".meta.json": "6d82c8a204297ceed0f4828cef35fe493b4c51c924e8dd86db70b3b0a2085af4",
    },
}
# SHA-256 of the images metadata (as sorted JSON) of test_image_metadata_is_unchanged at 7dbc9d4.
PINNED_VML_IMAGES = "52e1781ce512d343b494ef52d377c56d18908b71ec08d1f4f2be134337fb8aba"

# SHA-256 of each companion, produced by Pilcrow at 3a04edd, before shape lines (#176).
PINNED_NOT_SHAPES: dict[str, dict[str, str]] = {
    "group with a text box": {
        ".prose.md": "bf2035493559c9edf1578193bc090fb406a2245e1550747fb1649958af2546b7",
        ".meta.json": "d2b53f40d8c268ea35d30fa6bf70dfb21e977d9fd5015873dce3d77534f0bd11",
    },
    "shape and picture": {
        ".prose.md": "1f07be7feb865d86e12014f8990fe8a04d49648f5a3cd8eb3aff898b157b7920",
        ".meta.json": "cd1e47864e324d774d90a2ebdb06ab697efa5339e321a6cd2ea0502ccd160640",
    },
    "group of two shapes": {
        ".prose.md": "302f59cf7dbffb3d2ff4927c0ee5b696728dd177d953fe58e403053ead30a4c9",
        ".meta.json": "97c66497bc747df22e127d7abcdff884f7518d6e5939588e04cf5964072ea22f",
    },
    "wordart": {
        ".prose.md": "ef693dbfe39da8cf25776fe854dd2e7d0c1aa6ae6943cd1175b53ba8820ce601",
        ".meta.json": "c7a40af10eb93c5d75e5b4e74668b0f991896e25f262ed3cdfc0dbcd02009fad",
    },
    "text box shape": {
        ".prose.md": "7625108a3274a0b8f804c800254ebce0e51bbfd726b236519b62f10efe71d0b0",
        ".meta.json": "d2b53f40d8c268ea35d30fa6bf70dfb21e977d9fd5015873dce3d77534f0bd11",
    },
    "picture fill": {
        ".prose.md": "034af3851e14dfaf7ee7f3b858e8391bdd5a4dd33022eff2873d52e8c577da75",
        ".meta.json": "3f1f92148325e19a3b929bc8b3469c8fcbbfca94a8d0732e98f46f502b1a4558",
    },
    "linked text box": {
        ".prose.md": "54bec236b7e6cdb86fe21ed6b0f0e667b7a385976b27f2b54b17dd9bb0bcc12b",
        ".meta.json": "55a3d32e625732812d67bb1829a755cda81d7b91a6a99142627e4e7b91f8dd8f",
    },
    "vml group": {
        ".prose.md": "61b639c8e8ad443e9c9932f94090c8f589153335851a832353ac8bd5cdbf3034",
        ".meta.json": "5aa26fd702d3a6597c16ad383245c67f7020ebcda73fbe87959a07ae18f569ad",
    },
    "vml text box": {
        ".prose.md": "93d4702a7175a38b110b68079b9de14b93d074ac6299ac5046d3518d78028d0a",
        ".meta.json": "d2b53f40d8c268ea35d30fa6bf70dfb21e977d9fd5015873dce3d77534f0bd11",
    },
    "vml image fill": {
        ".prose.md": "9528a00d692de8a16298cae1c0e6fd8feef6acf7abec009f8bcef970a3f24a03",
        ".meta.json": "573d8009aa96112162e4a3f52f198716ab1b1c4bce98890679455b60972404b1",
    },
    "vml shape and picture": {
        ".prose.md": "64e56c2010ac167fe709c061632546deae51b956460e23662cd89ea42d61859d",
        ".meta.json": "01669817bcf0dfe5f855beb74364f59e82e4f312a86ad192a28ef87d9e0b94b2",
    },
    "vml ink": {
        ".prose.md": "1a3a3315a8646847dba92ca04989ea3268139ac9fec9a6f8a16840444cafee48",
        ".meta.json": "5a7fa9f10cc1a2c68772b44fed7cddb6b0e5fc18a736a38f1dfd16f2775b27b4",
    },
    "activex control": {
        ".prose.md": "a672d878f1f878a89b03b24eb129f57e328366b698ebb8593a1551626fcd7a37",
        ".meta.json": "a7005a3405b03034a49c5f79f09478ce72db02c14cd5dbdd40c093591843b4b1",
    },
    "pict with a control": {
        ".prose.md": "6b75a4b54dac320ca82dd9c8343fe06aabb60502f5ce1eb67c4d30efb4a93e81",
        ".meta.json": "3dc3e46d01fead4b37a68d1c0e8b2341c4700a4ede4aa4602f71a3942294f50e",
    },
    "shape and text in one run": {
        ".prose.md": "286108c755c5c12dd547be415d48c8b38585771e8ebf1661a4bdd2b0bd84b84f",
        ".meta.json": "a4326f5967de8820ddc910eb32ffb01fc5b521f17325f5dfad6df1be66c6cdb4",
    },
    "canvas": {
        ".prose.md": "5abdaf00920ad61e66d21594e61006f679cc3fc02f0caa99869e24e10aeadb2f",
        ".meta.json": "285ee63485f3c3c1a02fa1d66ab6eb22f8c4afb2026f349cba7cd80ca036414f",
    },
    "ink": {
        ".prose.md": "c09c14d84b281b34dfb776c85200d351a52d615e823b2f53afaa179f4be531b9",
        ".meta.json": "e2b52356252bc0fc10f4ce1898e402054e909e6f3a84954c79bbc4af355cbc28",
    },
    "ink beside a shape": {
        ".prose.md": "c09c14d84b281b34dfb776c85200d351a52d615e823b2f53afaa179f4be531b9",
        ".meta.json": "f61baa952a62e626c75504c8da3bd895f1b591bf0949fad1668b3076b9de8951",
    },
    "ink in a shape": {
        ".prose.md": "c09c14d84b281b34dfb776c85200d351a52d615e823b2f53afaa179f4be531b9",
        ".meta.json": "f61baa952a62e626c75504c8da3bd895f1b591bf0949fad1668b3076b9de8951",
    },
    "shape and picture in one copy": {
        ".prose.md": "286108c755c5c12dd547be415d48c8b38585771e8ebf1661a4bdd2b0bd84b84f",
        ".meta.json": "5c3030d678d7f39fdba990fc04792b571af4d348e4252d27436f911329a73548",
    },
}


if __name__ == "__main__":
    unittest.main()
