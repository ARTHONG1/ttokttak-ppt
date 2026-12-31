import json
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace as Object
from unittest import TestCase
from unittest.mock import patch
from zipfile import ZipFile

from engine.audit_and_studio import audit_deck_structure, validate_with_sdk
from engine.create_sample_template import build_sample_template
from engine.delivery import export_audited, file_digest
from engine.ooxml_engine import create_working_copy, validate_pptx
from engine.openxml_sdk import compare_errors
from engine.text_bounds import measure_slide, native_issues, read_bounds


def shape(sid=2):
    text = Object(BoundWidth=80, BoundHeight=20, BoundLeft=12, BoundTop=23)
    return Object(Id=sid, Type=17, Rotation=0, Width=100, Height=30, Left=10, Top=20,
                  TextFrame=Object(TextRange=text, Orientation=1))


class GeometryTests(TestCase):
    def test_native_offset_and_tolerance(self):
        sh = shape()
        sh.TextFrame.TextRange.BoundLeft = 8.5
        self.assertEqual(native_issues([read_bounds(sh) | {"shape_id": 2, "slide": 1}]), [])
        sh.TextFrame.TextRange.BoundLeft = 7
        sh.TextFrame.TextRange.BoundHeight = 35
        self.assertEqual(read_bounds(sh)["overflow_pt"], [3, 8])

    def test_group_and_skipped(self):
        child = shape()
        child.TextFrame.TextRange.BoundWidth = 140
        group = Object(Type=6, Rotation=0, GroupItems=[child])
        info = {"slide_number": 3, "shapes": [{"shape_id": 2, "text": "한글", "parent_group_id": 4}]}
        self.assertEqual(measure_slide(Object(Shapes=[group]), info)[0]["overflow_pt"], [40, 0])
        group.Rotation = 30
        self.assertEqual(measure_slide(Object(Shapes=[group]), info)[0]["skipped"], "rotated")
        self.assertEqual(measure_slide(Object(Shapes=[]), info)[0]["skipped"], "com_unavailable")

    def test_cells_use_relative_size_and_group_growth_per_row(self):
        table = shape()
        cell = shape()
        cell.TextFrame.TextRange.BoundTop = -10
        table.Table = Object(Cell=lambda r, c: Object(Shape=cell))
        info = {"slide_number": 1, "shapes": [{"shape_id": 2, "table": {
            "row_heights_pt": [15], "cells": [[{"text": "표", "is_spanned": False, "span_height": 1}] * 2]}}]}
        measures = measure_slide(Object(Shapes=[table]), info)
        self.assertEqual(len(measures), 2)
        self.assertEqual(measures[0]["overflow_pt"], [0, 0])
        issues = native_issues(measures)
        self.assertEqual(len(issues), 1)
        self.assertEqual(issues[0]["row_growth_pt"], 15)

    def test_actual_fit_supersedes_estimate(self):
        info = {"slide_size": {"width_pt": 960, "height_pt": 540}, "slides": [
            {"slide_number": 1, "shapes": [{"shape_id": 2, "name": "예시", "text": "내용",
             "bounds_pt": {"left": 10, "top": 20, "width": 100, "height": 30},
             "paragraphs": [{"text": "내용" * 30}]}]}]}
        self.assertTrue(audit_deck_structure(info, {})["issues"])
        measured = [read_bounds(shape()) | {"slide": 1, "shape_id": 2}]
        self.assertFalse(audit_deck_structure(info, {}, measured)["issues"])


class SchemaTests(TestCase):
    def test_duplicate_errors_counted(self):
        item = dict(id="invalid", part="/ppt/slides/slide1.xml", xpath="/node", description="error")
        diff = compare_errors([item, item], [item])
        self.assertEqual(diff["new_errors"], [item])
        self.assertEqual(compare_errors([], [item])["resolved_count"], 1)

    def test_real_sdk_finds_invalid_attribute_and_blocks_export(self):
        with TemporaryDirectory() as tmp:
            root = Path(tmp).resolve()
            source = build_sample_template(root / "검증.pptx")
            pair = create_working_copy(source, root / "workspace/working")
            work, base = Path(pair["working_path"]), Path(pair["baseline_path"])
            with ZipFile(base) as z, ZipFile(work, "w") as out:
                for n in z.namelist():
                    data = z.read(n)
                    if n == "ppt/slides/slide2.xml":
                        data = data.replace(b"<a:bodyPr", b'<a:bodyPr testAttribute="1"', 1)
                    out.writestr(n, data)
            self.assertTrue(validate_pptx(work)["valid"])
            result = validate_with_sdk(work, base)
            self.assertFalse(result["valid"])
            schema = result["openxml_sdk"]
            self.assertTrue(schema["completed"], schema)
            self.assertEqual(len(schema["new_errors"]), 1)
            self.assertEqual(schema["new_errors"][0]["part"], "/ppt/slides/slide2.xml")
            deck = {k + "_path": str(p) for k, p in [("working", work), ("baseline", base)]}
            deck.update(working_sha256=file_digest(work), baseline_sha256=file_digest(base))
            (root / "work").mkdir()
            manifest = {"deck": deck, "validation": result, "audit": {"native_text": {}, "error_count": 1}}
            (root / "work/studio-manifest.json").write_text(json.dumps(manifest), encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "validation errors"):
                export_audited(work, root, content_edits=True, reviewed_warnings=True)

    def test_sdk_unavailable_fails_closed(self):
        with TemporaryDirectory() as tmp, patch("engine.openxml_sdk.ensure_validator", side_effect=OSError("offline")):
            result = validate_with_sdk(build_sample_template(Path(tmp) / "test.pptx"))
            self.assertFalse(result["valid"])
            self.assertFalse(result["openxml_sdk"]["completed"])
