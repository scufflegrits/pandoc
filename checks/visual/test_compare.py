"""Generate tiny synthetic PDFs with searchable text and known page breaks."""
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

import pypdfium2
from PIL import Image


def pdf(path, pages, indent=10):
    objects = ["<< /Type /Catalog /Pages 2 0 R >>", "",
               "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"]
    kids = []
    for lines in pages:
        kids.append(f"{len(objects)+1} 0 R")
        stream = f"BT /F 10 Tf 12 TL {indent} 180 Td " + " ".join(f"({s}) Tj T*" for s in lines) + " ET"
        objects.extend([f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 200] "
                        f"/Resources << /Font << /F 3 0 R >> >> /Contents {len(objects)+2} 0 R >>",
                        f"<< /Length {len(stream)} >>\nstream\n{stream}\nendstream"])
    objects[1] = f"<< /Type /Pages /Kids [{' '.join(kids)}] /Count {len(kids)} >>"
    data = "%PDF-1.4\n"
    offsets = ["0000000000 65535 f "]
    for n, obj in enumerate(objects, 1):
        offsets.append(f"{len(data):010} 00000 n ")
        data += f"{n} 0 obj\n{obj}\nendobj\n"
    size = len(offsets)
    path.write_bytes((data + f"xref\n0 {size}\n" + "\n".join(offsets) +
                      f"\ntrailer << /Root 1 0 R /Size {size} >>\nstartxref\n{len(data)}\n%%EOF\n").encode())


class Visual(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        root = Path(tmp.name)
        self.a, self.b, self.out = root/"A.pdf", root/"B.pdf", root/"review"

    def compare(self, code):
        result = subprocess.run([sys.executable, Path(__file__).with_name("compare.py"),
                                 self.a, self.b, self.out], capture_output=True)
        self.assertEqual(result.returncode, code, result.stderr)
        return json.loads((self.out/"summary.json").read_bytes())

    def test_identical_and_refuse_overwrite(self):
        for path in [self.a, self.b]:
            pdf(path, [["PrivateCanary"], []])
        report = self.compare(0)
        self.assertEqual(len(report["pairs"]), 2)
        self.assertTrue(all(p["identical"] for p in report["pairs"]))
        self.assertEqual(report, self.compare(2))

    def test_missing_entries_and_reflow(self):
        first = ["List of Figures", "Figure 1 PrivateCanary", "Table 1 Parts"]
        x, y = ["One two three four five six"], ["Seven eight nine ten eleven twelve"]
        pdf(self.a, [first, x, y])
        pdf(self.b, [[first[0], first[2]], x+y])
        report = self.compare(1)
        pairs = {(p["original"], p["rebuilt"]) for p in report["pairs"]}
        self.assertTrue({(1,1),(2,2),(3,2)} <= pairs)
        self.assertEqual(report["pairs"][0]["figureLines"], [1,0])
        self.assertEqual(report["pairs"][0]["tableLines"], [1,1])
        for filename in ["index.html", "summary.json"]:
            self.assertNotIn("PrivateCanary", (self.out/filename).read_text(encoding="utf8"))
        with Image.open(self.out/"Diff1-1.png") as im:
            self.assertEqual(im.size, (600,400))

    def test_lost_indent(self):
        pdf(self.a, [["Same paragraph start"]], 46)
        pdf(self.b, [["Same paragraph start"]])
        self.assertEqual(self.compare(1)["pairs"][0]["horizontalShiftsPt"], [-36.0])

    def test_added_blank_page(self):
        pdf(self.a, [["Body"]])
        pdf(self.b, [["Body"], []])
        self.assertEqual({p["rebuilt"] for p in self.compare(1)["pairs"]}, {1,2})


if __name__ == "__main__":
    unittest.main()
