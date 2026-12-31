import io
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

import openpyxl
from PIL import Image

from engine.audit_and_studio import _overviews, validate_with_sdk
from engine.ooxml_engine import inspect_deck, apply_ooxml_ops
from engine.original import prepare_original


class OriginalDeckTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)

    def create(self, items):
        design = {"title": "교실에서 AI를 만날까?", "slides": [
            {"background": "F0F2FF", "items": items, "notes": "활동 시간은 2분입니다."}]}
        pair = prepare_original(design, self.root)
        path, base = Path(pair["working_path"]), Path(pair["baseline_path"])
        self.assertEqual(inspect_deck(base)["slides"][0]["shape_count"], 0)
        result = validate_with_sdk(path, base)
        self.assertTrue(result["valid"], result["errors"][:2])
        return path

    def test_editable_korean_and_vector_art(self):
        label = dict(type="text", text="시작!", box=[30, 20, 500, 80], size=32)
        curve = dict(type="path", box=[10, 120, 90, 90], fill="0000AA",
                     commands=[["M", 0, 0], ["C", 0, 200, 500, 400, 1000, 1000], ["Z"]])
        path = self.create([{"type": "group", "name": "그림과 글", "items": [label, curve]}])
        apply_ooxml_ops(path, [{"op": "replace_text", "find": "시작!", "replace": "도전!", "expected_count": 1}])
        slide = inspect_deck(path)["slides"][0]
        self.assertEqual(slide["shapes"][0]["group_child_count"], 2)
        self.assertEqual(slide["shapes"][1]["text"], "도전!")
        self.assertEqual(slide["shapes"][1]["paragraphs"][0]["style"]["font_ea"],
                         "Noto Sans CJK KR" if sys.platform == "linux" else "맑은 고딕")
        self.assertIn("활동 시간", slide["notes"])

    def test_chart_and_table(self):
        path = self.create([
            dict(type="chart", kind="column", box=[50, 40, 400, 300], categories=["월", "화"],
                 series=[dict(name="참여", values=[5, 9], color="336699")]),
            dict(type="table", box=[480, 50, 400, 200], rows=[["요일", "참여"], ["월", "5"], ["화", "9"]])
        ])
        with ZipFile(path) as archive:
            book = next(n for n in archive.namelist() if n.endswith(".xlsx"))
            sheet = openpyxl.load_workbook(io.BytesIO(archive.read(book))).active
            self.assertEqual(sheet["B3"].value, 9)
        self.assertEqual(inspect_deck(path)["slides"][0]["shapes"][1]["table"]["rows"], 3)

    def test_invalid_input_leaves_no_partial_deck(self):
        with self.assertRaisesRegex(ValueError, "Slide 1, item 1"):
            self.create([dict(type="chart", box=[1, 1, 30, 40], categories=["A"], series=[dict(values=[])])])
        self.assertFalse(list(self.root.glob("*.pptx")))

    def test_image_and_overview_pagination(self):
        image = self.root / "image.png"
        Image.new("RGB", (64, 48), "red").save(image)
        self.create([dict(type="image", file=str(image), box=[50, 40, 200, 200])])
        sheets = _overviews({"slides": [{"png_path": str(image), "width_px": 64, "height_px": 48}]*10}, self.root)
        self.assertEqual(len(sheets), 2)
        self.assertTrue(all(Path(p).exists() for p in sheets))
