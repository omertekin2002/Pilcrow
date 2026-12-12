"""ActiveX form controls pasted from a web page as ``[Form control]`` lines, with their state
fingerprinted in objects (issue #178).

Run with ``python -m unittest discover -s tests -v`` from the project root.
"""

from __future__ import annotations

import hashlib
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from typing import Any

from pilcrow.extract import extract

try:
    from .test_cli import (
        PKG_R,
        PROJECT,
        VML_O,
        R,
        V,
        image_rel,
        make_docx,
        ole_object,
        paragraph,
        run,
    )
    from .test_images import IMAGE_NOTE, figure, in_run, vml_rect
except ImportError:  # discovered with -s tests: the directory itself is on sys.path
    from test_cli import (  # type: ignore[no-redef]
        PKG_R,
        PROJECT,
        VML_O,
        R,
        V,
        image_rel,
        make_docx,
        ole_object,
        paragraph,
        run,
    )
    from test_images import IMAGE_NOTE, figure, in_run, vml_rect  # type: ignore[no-redef]

AX = "http://schemas.microsoft.com/office/2006/activeX"
CONTROL_REL = f"{R}/control"
BINARY_REL = "http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary"
MISSING_OBJECT_NOTE = ("Some chart, diagram, embedded object or imported chunk relationships are missing "
                       "or point to missing parts; those objects are recorded without a hash.")
CONTROL_NOTE = ("Form controls (ActiveX) are shown as [Form control] lines; their state is fingerprinted, "
                "not shown, so a changed value makes check stale.")
# Class IDs as Word writes them for pasted web form fields; their kinds are not inferred.
CLASS_A = "{5512D11A-5CC6-11CF-8D67-00AA00BDCE1D}"
CLASS_B = "{5512D124-5CC6-11CF-8D67-00AA00BDCE1D}"
WMF = "wmf preview bytes"
SHAPETYPE = (f'<v:shapetype xmlns:v="{V}" xmlns:o="{VML_O}" id="_x0000_t75" coordsize="21600,21600" o:spt="75" '
             'o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:stroke joinstyle="miter"/>'
             '<v:formulas><v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/></v:formulas>'
             '<v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/><o:lock v:ext="edit" aspectratio="t"/>'
             '</v:shapetype>')


def control(control_rid: str = "rId8", preview_rid: str = "rId7", *, shape_id: str = "_x0000_i1025",
            shapetype: bool = True, wrapper: str = "object") -> str:
    """A pasted web form control as Word writes it: a w:object (or w:pict) holding a v:shapetype,
    a v:shape whose v:imagedata is the control's WMF preview, and a w:control."""
    return (f'<w:{wrapper} w:dxaOrig="225" w:dyaOrig="225">{SHAPETYPE if shapetype else ""}'
            f'<v:shape xmlns:v="{V}" xmlns:o="{VML_O}" id="{shape_id}" type="#_x0000_t75" '
            f'style="width:20.25pt;height:18pt" o:ole=""><v:imagedata r:id="{preview_rid}" o:title=""/></v:shape>'
            f'<w:control r:id="{control_rid}" w:name="DefaultOcxName" w:shapeid="{shape_id}"/></w:{wrapper}>')


def ocx(class_id: str = CLASS_A, *, persistence: str = "persistStream", rid: str | None = "rId1",
        properties: str = "") -> str:
    """An activeX part: the control's class ID, persistence and properties, and its binary part's r:id."""
    binary = "" if rid is None else f' r:id="{rid}"'
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="no"?><ax:ocx xmlns:ax="{AX}" xmlns:r="{R}" '
            f'ax:classid="{class_id}" ax:persistence="{persistence}"{binary}>{properties}</ax:ocx>')


def binary_rels(target: str) -> str:
    return f'<Relationships xmlns="{PKG_R}"><Relationship Id="rId1" Type="{BINARY_REL}" Target="{target}"/></Relationships>'


def control_rel(rid: str, target: str, *, external: bool = False) -> str:
    mode = ' TargetMode="External"' if external else ""
    return f'<Relationship Id="{rid}" Type="{CONTROL_REL}" Target="{target}"{mode}/>'


def control_parts(number: int, state: str, class_id: str = CLASS_A, **options: Any) -> dict[str, str]:
    """activeX<number>.xml with its relationships and its binary part holding ``state``."""
    return {f"word/activeX/activeX{number}.xml": ocx(class_id, **options),
            f"word/activeX/_rels/activeX{number}.xml.rels": binary_rels(f"activeX{number}.bin"),
            f"word/activeX/activeX{number}.bin": state}


def form(*states: str, number: int = 1, rid: int = 7) -> tuple[str, dict[str, str], str]:
    """Runs holding one control per state, the parts they use (one WMF preview each, from
    activeX<number> and image<number> on) and their relationships (from rId<rid> on)."""
    runs, parts, rels = [], {}, []
    for index, state in enumerate(states):
        n, preview, link = number + index, f"rId{rid + 2 * index}", f"rId{rid + 2 * index + 1}"
        runs.append(in_run(control(link, preview, shape_id=f"_x0000_i{1025 + index}")))
        parts.update(control_parts(n, state))
        parts[f"word/media/image{n}.wmf"] = f"{WMF} {n}"
        rels += [image_rel(preview, f"media/image{n}.wmf"), control_rel(link, f"activeX/activeX{n}.xml")]
    return "".join(runs), parts, "".join(rels)


def sha(data: str) -> str:
    return hashlib.sha256(data.encode("utf-8")).hexdigest()


class ControlCase(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)

    def export(self, body: str, parts: dict[str, str] | None = None, relationships: str = "",
               name: str = "form.docx") -> tuple[str, dict[str, Any]]:
        make_docx(self.root / name, body, extra=parts, relationships=relationships)
        result = extract(self.root / name)
        return result.prose, result.metadata

    def plain_warnings(self) -> list[str]:
        return self.export(paragraph("Plain."), name="plain.docx")[1]["warnings"]


class FormControlTests(ControlCase):
    def test_controls_read_in_place_once_each_in_document_order(self) -> None:
        runs, parts, rels = form("first state", "second state")
        first, second = runs.split("</w:r>", 1)
        body = f"<w:p>{run('Name: ')}{first}</w:r>{run(' Email: ')}{second}{run(' Send.')}</w:p>"
        prose, meta = self.export(body, parts, rels)
        self.assertEqual(prose, "Name: [Form control] Email: [Form control] Send.\n")
        # Adjacent controls touch, as adjacent pictures do: nothing stands between them in Word either.
        prose, _ = self.export(f"<w:p>{run('Pick: ')}{runs}{run(' done.')}</w:p>", parts, rels, name="two.docx")
        self.assertEqual(prose, "Pick: [Form control][Form control] done.\n")

    def test_a_control_line_is_never_split_into_sentence_lines(self) -> None:
        runs, parts, rels = form("state")
        prose, _ = self.export(f"<w:p>{run('One. Two ')}{runs}{run(' three. Four.')}</w:p>", parts, rels)
        self.assertEqual(prose, "One.\nTwo [Form control] three.\nFour.\n")

    def test_objects_record_class_and_state_fingerprint(self) -> None:
        runs, parts, rels = form("first state", "second state")
        parts["word/activeX/activeX2.xml"] = ocx(CLASS_B)
        _, meta = self.export(f"<w:p>{runs}</w:p>", parts, rels)
        objects = meta["objects"]
        self.assertEqual([(o["kind"], o["part"], o["class"]) for o in objects],
                         [("form control", "word/document.xml", CLASS_A), ("form control", "word/document.xml", CLASS_B)])
        self.assertEqual(set(objects[0]), {"kind", "part", "class", "sha256"})
        self.assertNotEqual(objects[0]["sha256"], objects[1]["sha256"])
        self.assertEqual(meta["images"], [])
        self.assertEqual(meta["warnings"].count(MISSING_OBJECT_NOTE), 0)

    def test_warnings_hold_one_note_and_nothing_for_the_control_markup_or_parts(self) -> None:
        runs, parts, rels = form("a", "b", "c")
        _, meta = self.export(f"<w:p>{run('Form: ')}{runs}</w:p>", parts, rels)
        self.assertCountEqual(meta["warnings"], self.plain_warnings() + [CONTROL_NOTE])
        pict, pict_parts, pict_rels = form("a")
        _, meta = self.export(paragraph("Form:") + f"<w:p>{pict.replace('w:object', 'w:pict')}</w:p>",
                              pict_parts, pict_rels, name="pict.docx")
        self.assertCountEqual(meta["warnings"], self.plain_warnings() + [CONTROL_NOTE])
        self.assertEqual([o["kind"] for o in meta["objects"]], ["form control"])
        self.assertEqual(meta["images"], [])

    def test_a_pict_control_and_one_without_a_shapetype_read_the_same(self) -> None:
        _, parts, rels = form("state")
        for name, body in (("pict", control("rId8", "rId7", wrapper="pict")),
                           ("no shapetype", control("rId8", "rId7", shapetype=False))):
            with self.subTest(name):
                prose, meta = self.export(f"<w:p>{run('A ')}{in_run(body)}</w:p>", parts, rels)
                self.assertEqual(prose, "A [Form control]\n")
                self.assertCountEqual(meta["warnings"], self.plain_warnings() + [CONTROL_NOTE])

    def test_renumbered_parts_and_relationships_with_identical_bytes_change_nothing(self) -> None:
        runs, parts, rels = form("first", "second")
        make_docx(self.root / "a.docx", f"<w:p>{runs}</w:p>", extra=parts, relationships=rels)
        runs, parts, rels = form("first", "second", number=7, rid=20)
        make_docx(self.root / "b.docx", f"<w:p>{runs}</w:p>", extra=parts, relationships=rels)
        self.assertEqual(extract(self.root / "a.docx").outputs(), extract(self.root / "b.docx").outputs())

    def test_state_and_properties_are_fingerprinted(self) -> None:
        def fingerprints(parts: dict[str, str]) -> list[Any]:
            runs, base, rels = form("first", "second")
            prose, meta = self.export(f"<w:p>{runs}</w:p>", {**base, **parts}, rels, name="probe.docx")
            self.assertEqual(prose, "[Form control][Form control]\n")
            return [o["sha256"] for o in meta["objects"]]
        before = fingerprints({})
        changed = fingerprints({"word/activeX/activeX2.bin": "second, edited"})
        self.assertEqual(changed[0], before[0])
        self.assertNotEqual(changed[1], before[1])
        bag = '<ax:ocxPr ax:name="Value" ax:value="{value}"/><ax:ocxPr ax:name="Caption" ax:value="OK"/>'
        bag_parts = {"word/activeX/activeX1.xml": ocx(persistence="persistPropertyBag", rid=None,
                                                      properties=bag.format(value="yes"))}
        bagged = fingerprints(bag_parts)
        self.assertNotIn(None, bagged)
        reordered = {"word/activeX/activeX1.xml": ocx(persistence="persistPropertyBag", rid=None, properties=bag.format(
            value="yes").replace('ax:name="Value" ax:value="yes"', 'ax:value="yes" ax:name="Value"'))}
        self.assertEqual(fingerprints(reordered), bagged)
        edited = {"word/activeX/activeX1.xml": ocx(persistence="persistPropertyBag", rid=None,
                                                   properties=bag.format(value="no"))}
        self.assertNotEqual(fingerprints(edited)[0], bagged[0])
        self.assertNotEqual(fingerprints({"word/activeX/activeX1.xml": ocx(CLASS_B)})[0], before[0])
        self.assertNotEqual(fingerprints({"word/activeX/activeX1.xml": ocx(persistence="persistStorage")})[0], before[0])

    def test_a_missing_part_or_relationship_records_no_hash(self) -> None:
        cases = {
            "no relationship": ({}, ""),
            "missing activeX part": ({"word/media/image1.wmf": WMF},
                                     image_rel("rId7", "media/image1.wmf") + control_rel("rId8", "activeX/activeX1.xml")),
            "missing binary part": ({"word/media/image1.wmf": WMF, "word/activeX/activeX1.xml": ocx(),
                                     "word/activeX/_rels/activeX1.xml.rels": binary_rels("activeX1.bin")},
                                    image_rel("rId7", "media/image1.wmf") + control_rel("rId8", "activeX/activeX1.xml")),
            "missing binary relationship": ({"word/media/image1.wmf": WMF, "word/activeX/activeX1.xml": ocx()},
                                            image_rel("rId7", "media/image1.wmf")
                                            + control_rel("rId8", "activeX/activeX1.xml")),
        }
        for name, (parts, rels) in cases.items():
            with self.subTest(name):
                prose, meta = self.export(f"<w:p>{run('Field: ')}{in_run(control())}</w:p>", parts, rels)
                self.assertEqual(prose, "Field: [Form control]\n")
                [entry] = meta["objects"]
                self.assertEqual((entry["kind"], entry["sha256"]), ("form control", None))
                self.assertIn(MISSING_OBJECT_NOTE, meta["warnings"])
                self.assertIn(CONTROL_NOTE, meta["warnings"])
                self.assertEqual([w for w in meta["warnings"] if "Unsupported" in w], [])
        prose, meta = self.export(f"<w:p>{in_run(control())}</w:p>", {}, control_rel("rId8", "https://example.com/x",
                                                                                     external=True))
        self.assertEqual(prose, "[Form control]\n")
        self.assertEqual(meta["objects"], [{"kind": "form control", "part": "word/document.xml", "class": None,
                                            "target": "https://example.com/x"}])

    def test_controls_in_tracked_deletions_and_moves_do_not_appear(self) -> None:
        runs, parts, rels = form("state")
        for mark in ("del", "moveFrom"):
            with self.subTest(mark):
                body = (f'<w:p>{run("Kept.")}<w:{mark} w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z">'
                        f'{runs}</w:{mark}></w:p>')
                prose, meta = self.export(body, parts, rels)
                self.assertEqual(prose, "Kept.\n")
                self.assertNotIn("objects", meta)
                self.assertNotIn(CONTROL_NOTE, meta["warnings"])
                # Not shown, so its parts and preview still warn as unrendered.
                self.assertIn("Unrendered package part: word/activeX/activeX1.bin; changes to its content are not "
                              "compared.", meta["warnings"])
                self.assertIn("Unrendered package part: word/media/image1.wmf; changes to its content are not "
                              "compared.", meta["warnings"])

    def test_a_preview_something_else_uses_keeps_its_recording_or_warning(self) -> None:
        runs, parts, rels = form("state")
        # The same media part shown as a picture elsewhere is still recorded as an image.
        body = f"<w:p>{runs}</w:p>" + f"<w:p>{in_run(figure('rId9'))}</w:p>"
        _, meta = self.export(body, parts, rels + image_rel("rId9", "media/image1.wmf"))
        self.assertEqual(meta["images"], [{"part": "word/document.xml", "sha256": sha(f"{WMF} 1"),
                                           "bytes": len(f"{WMF} 1")}])
        self.assertIn(IMAGE_NOTE, meta["warnings"])
        # Used by an OLE object's preview, which is not recorded, it still warns as before.
        ole = ('<w:object><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="_x0000_i1030">'
               '<v:imagedata r:id="rId7"/></v:shape>'
               f'<o:OLEObject xmlns:o="{VML_O}" Type="Embed" ProgID="Excel.Sheet.12" ShapeID="_x0000_i1030" '
               'DrawAspect="Content" ObjectID="_1" r:id="rId10"/></w:object>')
        _, meta = self.export(f"<w:p>{runs}</w:p><w:p>{in_run(ole)}</w:p>", {**parts, "word/embeddings/x.bin": "x"},
                              rels + f'<Relationship Id="rId10" Type="{R}/oleObject" Target="embeddings/x.bin"/>',
                              name="ole.docx")
        self.assertIn("Unrendered package part: word/media/image1.wmf; changes to its content are not compared.",
                      meta["warnings"])
        # Referenced from another part's relationships, it still warns too.
        header = f'<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{paragraph("H")}</w:hdr>'
        _, meta = self.export(f"<w:p>{runs}</w:p>", {**parts, "word/header9.xml": header,
                                                     "word/_rels/header9.xml.rels": f'<Relationships xmlns="{PKG_R}">'
                                                     f'{image_rel("rId1", "media/image1.wmf")}</Relationships>'},
                              rels, name="header.docx")
        self.assertIn("Unrendered package part: word/media/image1.wmf; changes to its content are not compared.",
                      meta["warnings"])

    def test_a_control_in_a_header_names_its_part(self) -> None:
        runs, parts, rels = form("state")
        header = (f'<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="{R}">'
                  f'<w:p>{run("Head ")}{runs}</w:p></w:hdr>')
        header_rels = f'<Relationships xmlns="{PKG_R}">{rels}</Relationships>'
        body = ('<w:p><w:r><w:t>Body.</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId30"/>'
                '</w:sectPr>')
        prose, meta = self.export(body, {**parts, "word/header1.xml": header, "word/_rels/header1.xml.rels": header_rels},
                                  f'<Relationship Id="rId30" Type="{R}/header" Target="header1.xml"/>')
        self.assertIn("Head [Form control]", prose)
        self.assertEqual([(o["kind"], o["part"]) for o in meta["objects"]], [("form control", "header")])
        self.assertCountEqual([w for w in meta["warnings"] if "Unrendered" in w or "Unsupported" in w], [])

    def test_other_objects_keep_their_placeholders(self) -> None:
        cases = {
            "OLE object": in_run(ole_object("rId9")),
            "w:object without a control or OLE object": in_run(f'<w:object>{vml_rect(tag="shape")}</w:object>'),
            "control beside an OLE object": in_run(ole_object("rId9").replace("</w:object>",
                                                                             '<w:control r:id="rId8"/></w:object>')),
            "control beside a text box": in_run('<w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox>'
                                                '<w:txbxContent><w:p/></w:txbxContent></v:textbox></v:shape>'
                                                '<w:control r:id="rId8"/></w:pict>'),
        }
        for name, body in cases.items():
            with self.subTest(name):
                prose, meta = self.export(f"<w:p>{run('X ')}{body}</w:p>")
                self.assertNotIn("[Form control]", prose)
                self.assertNotIn(CONTROL_NOTE.split(";")[0], prose)
                self.assertTrue("[Unsupported" in prose or "[Text box]" in prose, prose)


class FormControlCommandTests(ControlCase):
    def pilcrow(self, *args: str, code: int = 0) -> str:
        env = {**os.environ, "PYTHONPATH": str(PROJECT / "src")}
        result = subprocess.run([sys.executable, "-m", "pilcrow", *args], capture_output=True, text=True,
                                timeout=60, cwd=self.root, env=env)
        self.assertEqual(result.returncode, code, result.stdout + result.stderr)
        return result.stdout

    def test_changing_a_controls_state_makes_check_stale_and_review_names_it(self) -> None:
        runs, parts, rels = form("first", "second", "third")
        body = f"<w:p>{run('Form: ')}{runs}</w:p>"
        make_docx(self.root / "form.docx", body, extra=parts, relationships=rels)
        make_docx(self.root / "old.docx", body, extra=parts, relationships=rels)
        self.pilcrow("export", "form.docx")
        self.pilcrow("check", "form.docx")
        make_docx(self.root / "form.docx", body, extra={**parts, "word/activeX/activeX3.bin": "third, ticked"},
                  relationships=rels)
        self.assertEqual(extract(self.root / "form.docx").prose, extract(self.root / "old.docx").prose)
        self.pilcrow("check", "form.docx", code=1)
        report = self.pilcrow("review", "old.docx", "form.docx", code=1)
        self.assertIn("~ form control 3 (word/document.xml) changed", report)
        self.assertIn("Prose: no changes", report)

    def test_adding_or_removing_a_control_changes_prose_and_objects(self) -> None:
        runs, parts, rels = form("first")
        make_docx(self.root / "one.docx", f"<w:p>{run('Name: ')}{runs}</w:p>", extra=parts, relationships=rels)
        second, second_parts, second_rels = form("second", number=2, rid=9)
        make_docx(self.root / "two.docx", f"<w:p>{run('Name: ')}{runs}{run(' Email: ')}{second}</w:p>",
                  extra={**parts, **second_parts}, relationships=rels + second_rels)
        added = self.pilcrow("review", "one.docx", "two.docx", code=1)
        self.assertIn("+ added form control 2 (word/document.xml): sha256 ", added)
        self.assertIn("+Name: [Form control] Email: [Form control]", added)
        self.assertNotIn("Warnings:", added)
        removed = self.pilcrow("review", "two.docx", "one.docx", code=1)
        self.assertIn("- removed form control 2 (word/document.xml): sha256 ", removed)
        self.assertIn("-Name: [Form control] Email: [Form control]", removed)


if __name__ == "__main__":
    unittest.main()
