r"""Run with .venv\Scripts\python.exe -m unittest discover -s tests -v"""
import json
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from lxml import etree

from engine.create_sample_template import build_sample_template
from engine.delivery import compare_template, export_audited, file_digest
from engine.ooxml_engine import (
    NS, _replace_in_paragraph_xml, apply_ooxml_ops, create_working_copy, inspect_deck,
)


class TextTests(unittest.TestCase):
    def test_mixed_matches(self):
        xml = f'''<a:p xmlns:a="{NS['a']}">
        <a:r><a:rPr b="1"><a:ea typeface="맑은 고딕"/></a:rPr><a:t>앞 2025 20</a:t></a:r>
        <a:r><a:rPr i="1"><a:hlinkClick/></a:rPr><a:t>25 뒤</a:t></a:r>
        </a:p>'''
        p = etree.fromstring(xml)
        def styles():
            return [etree.tostring(x) for x in p.findall("a:r/a:rPr", NS)]
        old = styles()
        self.assertEqual(_replace_in_paragraph_xml(p, "2025", "2036년"), 2)
        self.assertEqual([n.text for n in p.findall("a:r/a:t", NS)], ["앞 2036년 20", "36년 뒤"])
        self.assertEqual(styles(), old)

    def test_boundaries(self):
        for sep in ["<a:br/>", "<a:fld><a:t>2</a:t></a:fld>"]:
            p = etree.fromstring(f'<a:p xmlns:a="{NS["a"]}"><a:r><a:t>앞</a:t></a:r>{sep}<a:r><a:t>뒤</a:t></a:r></a:p>')
            self.assertEqual(_replace_in_paragraph_xml(p, "앞뒤", ""), 0)
            with self.assertRaises(ValueError):
                _replace_in_paragraph_xml(p, "", "삽입")


class TemplateTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name).resolve()
        self.folder = self.root / "workspace/working"
        self.src = build_sample_template(self.root / "양식.pptx")
        pair = create_working_copy(self.src, self.folder)
        self.work, self.base = Path(pair["working_path"]), Path(pair["baseline_path"])
        self.op = dict(op="replace_text", slide=2, find="사업 부문", replace="사업 종류", expected_count=1)

    def test_table_and_embedded_workbook(self):
        result = apply_ooxml_ops(self.work, [self.op])
        self.assertTrue(result["validation"]["valid"])
        self.assertEqual(result["results"][0]["targets"][0]["slide"], 2)
        diff = compare_template(self.base, self.work)
        self.assertEqual(diff["changed_parts"], ["ppt/slides/slide2.xml"])
        self.assertFalse(diff["non_text_changes"])
        with ZipFile(self.work) as z:
            self.assertTrue(any(x.endswith(".xlsx") for x in z.namelist()))
            self.assertIn("사업 종류", z.read("ppt/slides/slide2.xml").decode())

    def test_expected_count_rolls_back(self):
        for prefix in [[], [{"op": "clone_slide", "slide": 3}]]:
            with self.assertRaisesRegex(ValueError, "expected 1"):
                apply_ooxml_ops(self.work, prefix + [self.op, self.op])
            self.assertEqual(file_digest(self.src), file_digest(self.work))

    def test_prepare_collision_and_baseline_protection(self):
        apply_ooxml_ops(self.work, [self.op])
        second = create_working_copy(self.src, self.folder)
        self.assertNotEqual(file_digest(self.work), file_digest(self.src))
        self.assertNotEqual(str(self.work), second["working_path"])
        self.assertEqual(file_digest(self.base), file_digest(self.src))
        with self.assertRaises(ValueError):
            apply_ooxml_ops(self.base, [self.op])
        with self.assertRaises(ValueError):
            create_working_copy(self.src, self.folder, "../escape")

    def rewrite_part(self, output, part, old, new):
        with ZipFile(self.src) as z, ZipFile(output, "w") as out:
            for n in z.namelist():
                data = z.read(n)
                out.writestr(n, data.replace(old, new) if n == part else data)

    def test_potx(self):
        template = self.root / "실제양식.potx"
        self.rewrite_part(template, "[Content_Types].xml", b"presentationml.presentation.main",
                          b"presentationml.template.main")
        original = file_digest(template)
        prepared = create_working_copy(template, self.folder)
        self.assertEqual(inspect_deck(prepared["working_path"])["slide_count"], 3)
        self.assertEqual(original, file_digest(template))
        self.assertFalse(compare_template(self.src, Path(prepared["baseline_path"]))["protected_changes"])

    def test_invalid_template_leaves_no_pair(self):
        source = self.root / "invalid.potx"
        source.write_bytes(self.src.read_bytes())
        with self.assertRaises(ValueError):
            create_working_copy(source, self.folder)
        self.assertFalse(list(self.folder.glob("invalid.*")))

    def manifest(self, issues=None):
        record = {"deck": {}, "validation": {"valid": True}, "template_diff": compare_template(self.base, self.work),
                  "audit": {"error_count": 0, "warning_count": len(issues or []), "new_issues": issues or []}}
        record["validation"]["openxml_sdk"] = {"completed": True, "total": 0, "new_errors": []}
        record["audit"]["native_text"] = {"measured": 1}
        for key, path in [("working", self.work), ("baseline", self.base)]:
            record["deck"][key + "_path"] = str(path)
            record["deck"][key + "_sha256"] = file_digest(path)
        (self.root / "work").mkdir(exist_ok=True)
        (self.root / "work/studio-manifest.json").write_text(json.dumps(record), encoding="utf8")

    def test_export_requires_latest_and_keeps_previous(self):
        self.manifest()
        apply_ooxml_ops(self.work, [self.op])
        with self.assertRaisesRegex(ValueError, "latest audit"):
            export_audited(self.work, self.root)
        self.manifest([{"kind": "text_overflow_risk"}])
        with self.assertRaisesRegex(ValueError, "warnings"):
            export_audited(self.work, self.root)
        for name in ["양식.pptx", "양식_v2.pptx"]:
            output = Path(export_audited(self.work, self.root, reviewed_warnings=True)["output_path"])
            self.assertEqual(output.name, name)
            self.assertEqual(file_digest(output), file_digest(self.work))
        with self.assertRaises(ValueError):
            export_audited(self.work, self.root, "../escape", reviewed_warnings=True)

    def test_master_damage_is_blocked(self):
        self.rewrite_part(self.work, "ppt/theme/theme1.xml", b"Calibri", b"Changed")
        self.manifest()
        for mixed in [False, True]:
            with self.assertRaisesRegex(ValueError, "theme1.xml"):
                export_audited(self.work, self.root, content_edits=mixed)

    def test_explicit_mixed_edit(self):
        result = apply_ooxml_ops(self.work, [{"op": "set_notes", "slide": 1, "text": "발표자 메모"}])
        self.assertTrue(result["validation"]["valid"])
        self.manifest()
        with self.assertRaises(ValueError):
            export_audited(self.work, self.root)
        export_audited(self.work, self.root, content_edits=True)
