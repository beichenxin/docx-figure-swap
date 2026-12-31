"""Exercise the public CLI with synthetic documents in isolated directories."""

import hashlib
import json
import subprocess
import sys
import unittest
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from docx import Document
from docx.oxml import OxmlElement
from docx.shared import Inches
from lxml import etree
from PIL import Image

CLI = Path(__file__).resolve().with_name("docx_figure_swap.py")
CAPTIONS = ["Figure 1. Baseline", "Figure 2. Comparison"]


def image_bytes(color, size=(40, 40), kind="PNG"):
    stream = BytesIO()
    Image.new("RGB", size, color).save(stream, format=kind)
    return stream.getvalue()


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


class FigureSwapTests(unittest.TestCase):
    def setUp(self):
        scratch = TemporaryDirectory()
        self.addCleanup(scratch.cleanup)
        self.root = Path(scratch.name)
        self.source = self.root / "report.docx"
        self.plan = self.root / "plan.json"
        self.output = self.root / "report.revised.docx"
        self.audit = self.root / "report.revised.audit.json"
        self.new = self.root / "new.png"
        self.new.write_bytes(image_bytes("green", (80, 40)))

        doc = Document()
        doc.add_paragraph("Summary")
        for color, caption in zip(("blue", "red"), CAPTIONS):
            doc.add_picture(BytesIO(image_bytes(color)), width=Inches(2))
            doc.add_paragraph(caption)
        doc.save(self.source)

    def invoke(self, *args, success=True):
        result = subprocess.run(
            [sys.executable, str(CLI), *args],
            cwd=self.root,
            check=False,
            text=True,
            capture_output=True,
            timeout=30,
        )
        self.assertEqual(result.returncode == 0, success, result.stdout + result.stderr)

    def prepare(self):
        self.invoke("plan", self.source.name, self.plan.name)
        plan = json.loads(self.plan.read_text(encoding="utf-8"))
        self.assertEqual(plan["source"], self.source.name)
        self.assertEqual(plan["source_sha256"], digest(self.source))
        self.assertEqual(plan["output"], self.output.name)
        self.assertIn("skipped", plan)
        return plan

    def select_first(self):
        plan = self.prepare()
        plan["replacements"][0]["image"] = self.new.name
        return plan

    def apply_plan(self, plan, *options, success=True):
        self.plan.write_text(json.dumps(plan), encoding="utf-8")
        self.invoke("apply", self.plan.name, *options, success=success)

    def assert_no_output(self):
        self.assertFalse(self.output.exists())
        self.assertFalse(self.audit.exists())

    def test_replace_one_picture_and_verify_audit(self):
        original_hash = digest(self.source)
        plan = self.prepare()
        first, second = plan["replacements"]
        self.assertEqual([first["caption"], second["caption"]], CAPTIONS)
        self.assertIsNone(first["image"])
        self.assertIsNone(second["image"])
        first["image"] = self.new.name
        self.apply_plan(plan, "--dry-run")
        self.assert_no_output()
        self.apply_plan(plan)

        self.assertEqual(digest(self.source), original_hash)
        before, after = Document(self.source), Document(self.output)
        self.assertEqual(
            [p.text for p in before.paragraphs], [p.text for p in after.paragraphs]
        )
        updated, unchanged = after.inline_shapes
        self.assertEqual((updated.width, updated.height), (Inches(2), Inches(1)))
        self.assertEqual((unchanged.width, unchanged.height), (Inches(2), Inches(2)))
        with ZipFile(self.source) as old, ZipFile(self.output) as new:
            self.assertEqual(new.read(first["part"].lstrip("/")), self.new.read_bytes())
            other = second["part"].lstrip("/")
            self.assertEqual(new.read(other), old.read(other))

        raw = self.audit.read_text(encoding="utf-8")
        audit = json.loads(raw)
        self.assertEqual(audit["source_sha256"], original_hash)
        self.assertEqual(audit["output_sha256"], digest(self.output))
        self.assertIs(audit["rendered"], False)
        self.assertIn(first["part"], audit["changed_parts"])
        self.assertNotIn(second["part"], audit["changed_parts"])
        for private_value in [str(self.root), str(self.root.resolve()), *CAPTIONS]:
            self.assertNotIn(json.dumps(private_value)[1:-1], json.dumps(audit))

    def test_existing_plan_is_preserved(self):
        self.plan.write_bytes(b"existing plan")
        self.invoke("plan", self.source.name, self.plan.name, success=False)
        self.assertEqual(self.plan.read_bytes(), b"existing plan")

    def test_existing_output_or_audit_is_preserved(self):
        plan = self.select_first()
        for occupied in (self.output, self.audit):
            with self.subTest(file=occupied.name):
                occupied.write_bytes(b"existing file")
                self.apply_plan(plan, success=False)
                self.assertEqual(occupied.read_bytes(), b"existing file")
                occupied.unlink()
                self.assert_no_output()

    def test_changed_source_is_rejected(self):
        plan = self.select_first()
        doc = Document(self.source)
        doc.add_paragraph("New section")
        doc.save(self.source)
        self.apply_plan(plan, success=False)
        self.assert_no_output()

    def test_missing_selection_is_rejected(self):
        self.apply_plan(self.prepare(), success=False)
        self.assert_no_output()

    def test_tampered_plan_is_rejected(self):
        plan = self.select_first()
        first, second = plan["replacements"]
        for field in ("caption", "part"):
            with self.subTest(field=field):
                swapped = [
                    {**first, field: second[field]},
                    {**second, field: first[field]},
                ]
                self.apply_plan({**plan, "replacements": swapped}, success=False)
                self.assert_no_output()
        self.apply_plan({**plan, "replacements": [first, first]}, success=False)
        self.assert_no_output()

    def test_jpeg_with_png_extension_is_rejected(self):
        self.new.write_bytes(image_bytes("green", kind="JPEG"))
        self.apply_plan(self.select_first(), success=False)
        self.assert_no_output()

    def assert_first_picture_protected(self, doc):
        doc.save(self.source)
        plan = self.prepare()
        entries = {entry["caption"]: entry for entry in plan["replacements"]}
        self.assertIn(CAPTIONS[1], entries)
        if CAPTIONS[0] in entries:
            entries[CAPTIONS[0]]["image"] = self.new.name
            self.apply_plan(plan, success=False)
        self.assert_no_output()

    def test_reused_image_part_is_protected(self):
        doc = Document(self.source)
        doc.add_picture(BytesIO(image_bytes("blue")), width=Inches(1))
        doc.add_paragraph("Figure 3. Detail")
        self.assert_first_picture_protected(doc)

    def test_word_dpi_extension_is_preserved(self):
        doc = Document(self.source)
        blip = doc.inline_shapes[0]._inline.graphic.graphicData.pic.blipFill.blip
        extension = etree.SubElement(
            etree.SubElement(blip, OxmlElement("a:extLst").tag),
            OxmlElement("a:ext").tag,
        )
        extension.set("uri", "{28A0092B-C50C-407E-A947-70E740481C1C}")
        dpi = "{http://schemas.microsoft.com/office/drawing/2010/main}useLocalDpi"
        etree.SubElement(extension, dpi, val="0")
        doc.save(self.source)
        self.apply_plan(self.select_first())
        updated = Document(self.output).inline_shapes[0]._inline
        self.assertEqual(updated.find(".//" + dpi).get("val"), "0")

    def test_shared_header_image_is_protected(self):
        doc = Document(self.source)
        doc.sections[0].header.paragraphs[0].add_run().add_picture(
            BytesIO(image_bytes("blue")), width=Inches(1)
        )
        self.assert_first_picture_protected(doc)

    def test_same_aspect_preserves_document_xml(self):
        self.new.write_bytes(image_bytes("green", (300, 300)))
        self.apply_plan(self.select_first())
        with ZipFile(self.source) as old, ZipFile(self.output) as new:
            self.assertEqual(
                old.read("word/document.xml"), new.read("word/document.xml")
            )

    def test_batch_replacement_preserves_table(self):
        doc = Document(self.source)
        doc.add_table(1, 1).cell(0, 0).text = "Reference value"
        doc.save(self.source)
        plan = self.select_first()
        (self.root / "other.png").write_bytes(image_bytes("yellow", (60, 90)))
        plan["replacements"][1]["image"] = "other.png"
        self.apply_plan(plan)
        result = Document(self.output)
        self.assertEqual(result.tables[0].cell(0, 0).text, "Reference value")
        self.assertEqual(
            [shape.height for shape in result.inline_shapes], [Inches(1), Inches(3)]
        )

    def test_cropped_picture_is_protected(self):
        doc = Document(self.source)
        fill = doc.inline_shapes[0]._inline.graphic.graphicData.pic.blipFill
        crop = OxmlElement("a:srcRect")
        crop.set("l", "10000")
        fill.insert(1, crop)
        self.assert_first_picture_protected(doc)


if __name__ == "__main__":
    unittest.main()
