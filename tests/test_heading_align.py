import sys
import unittest
from pathlib import Path

import fitz

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
import heading_align as ha          # noqa: E402
import ncr_email as ne              # noqa: E402

R71 = Path.home() / "Report_134_Jane_Street_3_0_NYC___Special_Inspections_Report_Template_07_12_2026_12_17_06.pdf"


def _report(tagged=True):
    """Two headings: one at the margin, one pushed right by a tiny PlanRadar-style tag."""
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    page.insert_text((28.5, 120), "B. Follow-Up Items", fontsize=10.5, fontname="hebo")
    page.insert_text((30, 150), "Body text at the table margin.", fontsize=9, fontname="helv")
    if tagged:
        page.insert_text((28.5, 200), "###issue12345678###", fontsize=2.25, fontname="hebo")
        page.insert_text((51.75, 200), "C. Non-Conformance Observation 12.NC.1", fontsize=10.5, fontname="hebo")
    else:
        page.insert_text((28.5, 200), "C. Non-Conformance Observation 12.NC.1", fontsize=10.5, fontname="hebo")
    page.insert_text((30, 230), "Subject: Missing end dams", fontsize=9, fontname="helv")
    return doc.tobytes()


def _starts(pdf):
    return {t: round(x0, 1) for p in fitz.open(stream=pdf) for t, _y, x0, _tag in ha._headings(p)}


class HeadingAlignTests(unittest.TestCase):
    def test_tagged_heading_moves_to_margin(self):
        r = ha.align_headings(_report())
        self.assertEqual(len(r.fixed), 1)
        self.assertEqual(_starts(r.pdf)["C. Non-Conformance Observation 12.NC.1"], 28.5)
        self.assertIn("section C", r.note())
        page = fitz.open(stream=r.pdf)[0]
        self.assertIn("###issue12345678###", page.get_text())          # tag kept as text...
        words = [w for w in page.get_text("words") if w[4].startswith("Subject")]
        self.assertAlmostEqual(words[0][0], 30, delta=0.2)              # ...and other text untouched

    def test_tag_is_no_longer_drawn(self):
        r = ha.align_headings(_report())
        tag_area = fitz.Rect(28, 196, 52, 201)
        pix = fitz.open(stream=r.pdf)[0].get_pixmap(clip=fitz.Rect(52, 196, 60, 201), dpi=144)
        self.assertTrue(pix.width > 0)
        # the heading now covers the tag's old spot, so compare against an untagged report
        clean = fitz.open(stream=_report(tagged=False))[0].get_pixmap(clip=tag_area, dpi=144)
        fixed = fitz.open(stream=r.pdf)[0].get_pixmap(clip=tag_area, dpi=144)
        self.assertEqual(clean.samples, fixed.samples)

    def test_only_section_headings_move(self):
        """A bold 9 pt "B. ..." line (e.g. in a table cell) is not a section heading."""
        doc = fitz.open(stream=_report(tagged=False))
        doc[0].insert_text((60, 300), "B. Item in a table cell", fontsize=9, fontname="hebo")
        r = ha.align_headings(doc.tobytes())
        self.assertEqual(r.fixed, [])
        self.assertNotIn("B. Item in a table cell", _starts(r.pdf))

    def test_aligned_report_is_unchanged(self):
        pdf = _report(tagged=False)
        r = ha.align_headings(pdf)
        self.assertEqual(r.fixed, [])
        self.assertIs(r.pdf, pdf)
        self.assertEqual(ha.align_headings(ha.align_headings(_report()).pdf).fixed, [])   # runs once only

    @unittest.skipUnless(R71.exists(), "report #71 not available")
    def test_report_71(self):
        pdf = R71.read_bytes()
        r = ha.align_headings(pdf)
        self.assertEqual([t.split(".")[0] for _, t in r.fixed], ["A", "C", "D", "E"])
        self.assertEqual(set(_starts(r.pdf).values()), {28.5})
        self.assertEqual(ne.build_email(ne.extract_summary(r.pdf)).text,
                         ne.build_email(ne.extract_summary(pdf)).text)


if __name__ == "__main__":
    unittest.main()
