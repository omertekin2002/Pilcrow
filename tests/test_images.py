"""Pictures in prose: ``[Image <hash>: <alt text>]`` instead of a placeholder (issue #132).

Run with ``python -m unittest discover -s tests -v`` from the project root.
"""

from __future__ import annotations

import hashlib
import json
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
        WP,
        A,
        R,
        W,
        anchored,
        drawing_text_box,
        image_rel,
        make_docx,
        modern_text_box,
        paragraph,
        quoted,
        run,
        short_hash,
        vml_picture,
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
        WP,
        A,
        R,
        W,
        anchored,
        drawing_text_box,
        image_rel,
        make_docx,
        modern_text_box,
        paragraph,
        quoted,
        run,
        short_hash,
        vml_picture,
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


class PictureLineTests(unittest.TestCase):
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
            "vml": (anchored("Legacy:", vml_picture("rId5")), PINNED["vml"]),
            "boxed": (anchored("Boxed:", modern_text_box(paragraph("Grouped box."), picture=True)), PINNED["boxed"]),
            "mixed": (anchored("Mixed:", figure(content=pic() + shape)), PINNED["mixed"]),
            "shape": (anchored("Shape:", drawing_text_box("").replace("<wps:txbx><w:txbxContent></w:txbxContent></wps:txbx>", "")),
                      PINNED["shape"]),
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


# SHA-256 of each companion, produced by Pilcrow at 415642e, before picture lines.
PINNED: dict[str, dict[str, str]] = {
    "group": {
        ".prose.md": "a7f65c5ea062ea95600d65c10774431d3c72d072141ae3d6d21c1807568a0662",
        ".meta.json": "c5f2fc0538e05501dc8368727c27bf83efec7f9470891c8d4985cc83ec9267dd",
    },
    "vml": {
        ".prose.md": "87547cca65d7a784dd0660ff59d9e163226c9c9a9acc25033fd67e36b7bfead2",
        ".meta.json": "bb1b0043ab343f747e363f1fcedf3df62513d2a485de2cf5b8eace34e58a8185",
    },
    "boxed": {
        ".prose.md": "709ec5ee8778065d998984c87ea2d18c0e94174025e174c4e22de9a3ab6befd6",
        ".meta.json": "f3c3b30c8edf96d9d1d08257ab15a07166225517bbc5cbfb6739e6042b346e37",
    },
    "mixed": {
        ".prose.md": "1f07be7feb865d86e12014f8990fe8a04d49648f5a3cd8eb3aff898b157b7920",
        ".meta.json": "af0b7ac4da36cf5aa0b4625136e096f21c440e5bc79f06e80c9d900eac8b6641",
    },
    "shape": {
        ".prose.md": "24b163efade34cbb4016748b80901bcbed4cfc1cc30c1e9c645540f93b30342e",
        ".meta.json": "b5ca7f9b91d073d808f1ec219af774fa7aff1314b4cc868cecefaf259d6e3c6a",
    },
    "plain": {
        ".prose.md": "6a91bdd0bebbb99403fd12e50c43e7ef0f8849823aa78ff02a56621770b72ce6",
        ".meta.json": "93e098328b45fe3b9283a1927268018e18ec39b0b4bc14ad381672ec1dd7fc4d",
    },
}


if __name__ == "__main__":
    unittest.main()
