from pathlib import Path
import sys
import tempfile
import unittest
from zipfile import ZipFile
from lxml import etree

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
sys.path.insert(0, str(ROOT / "examples"))
from audit_academic_docx import audit, field_instructions
from compare_docx import compare
from make_demo import make_demo
from omml_helpers import simple_identifier_mathml, set_math_size, M_NS, W_NS
from docx import Document


class ThesisFormattingSkillTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_good_demo(self):
        path = self.root / "good.docx"
        make_demo(path)
        report = audit(path, strict=True)
        self.assertEqual(report["errors"], [], report)
        self.assertEqual(report["omml_total"], 1)
        self.assertEqual(report["ref_fields"], 1)
        self.assertEqual(report["seq_fields"]["Table"], 1)

    def test_missing_bookmark(self):
        path = self.root / "broken.docx"
        make_demo(path, broken=True)
        report = audit(path, strict=True)
        self.assertTrue(any("missing" in item for item in report["errors"]))

    def test_no_math_opt_out(self):
        path = self.root / "plain.docx"
        doc = Document()
        doc.add_paragraph("Hello world.")
        doc.save(path)
        self.assertTrue(audit(path, strict=True)["errors"])
        self.assertFalse(audit(path, strict=True, allow_no_math=True)["errors"])

    def test_malformed_xml(self):
        path = self.root / "brokenxml.docx"
        with ZipFile(path, "w") as z:
            z.writestr("word/document.xml", "<oops")
            z.writestr("word/styles.xml", "<root/>")
        self.assertTrue(audit(path)["errors"])

    def test_split_fields(self):
        root = etree.fromstring('''<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:r><w:fldChar w:fldCharType="begin"/></w:r>
        <w:r><w:instrText> RE</w:instrText></w:r><w:r><w:instrText>F target </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="end"/></w:r>
        <w:fldSimple w:instr="SEQ Figure"/>
        </w:p>''')
        self.assertEqual(field_instructions(root), ["REF target", "SEQ Figure"])

    def test_integrity_compare(self):
        p = self.root / "original.docx"
        q = self.root / "edited.docx"
        make_demo(p)
        self.assertTrue(compare(p, p)["equal_for_selected_checks"])
        doc = Document(p)
        doc.paragraphs[0].runs[0].bold = True
        doc.save(q)
        self.assertTrue(compare(p, q)["equal_for_selected_checks"])
        doc.paragraphs[0].runs[0].text = "Changed visible content"
        doc.save(q)
        self.assertFalse(compare(p, q)["equal_for_selected_checks"])

    def test_math_helpers(self):
        xml = etree.fromstring(simple_identifier_mathml("x", sub="i").encode())
        self.assertEqual(xml.xpath("count(//*[local-name()='msub'])"), 1)
        omml = etree.fromstring(f'<m:oMath xmlns:m="{M_NS}"><m:r><m:t>x</m:t></m:r></m:oMath>')
        set_math_size(omml, 12)
        self.assertEqual(omml.find(f".//{{{W_NS}}}sz").get(f"{{{W_NS}}}val"), "24")


if __name__ == "__main__":
    unittest.main()
