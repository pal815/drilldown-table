"""Word corner geometry must survive editing, not just look merged in a screenshot."""
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import drilldown_table as g

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
BIN = Path(os.environ.get("DRILLDOWN_BIN", ROOT/"bin/windows-x64/drilldown-table.exe")).resolve()


def read_table(path):
    with ZipFile(path) as z:
        doc = ET.fromstring(z.read("word/document.xml"))
    cells = {}
    for i, row in enumerate(doc.iter(W+"tr"), 1):
        j = 1
        for tc in row.findall(W+"tc"):
            pr = tc.find(W+"tcPr")
            span = pr.find(W+"gridSpan")
            width = 1 if span is None else int(span.get(W+"val"))
            merge = pr.find(W+"vMerge")
            borders = {e.tag.split("}")[1]:e.get(W+"val") for e in pr.find(W+"tcBorders")}
            cells[i,j] = (width, None if merge is None else merge.get(W+"val","continue"), borders)
            j += width
    return cells


class Geometry(unittest.TestCase):
    def exercise(self, native):
        with tempfile.TemporaryDirectory() as tmp:
            def render(name, orientation, style="corner"):
                f = ROOT/"examples"/(name+".yaml")
                path = Path(tmp)/"document.docx"
                if native:
                    subprocess.run([BIN,f,path,orientation,"grey",style],check=True,capture_output=True)
                else:
                    g.generate(g.load_data(f),path,orientation,"grey",style)
                return read_table(path)

            cells = render("sample_column","row")
            self.assertEqual(cells[3,1][0],2)
            self.assertEqual(cells[4,1][1],"restart")
            self.assertEqual([cells[r,1][1] for r in range(5,9)], ["continue"]*4)
            self.assertEqual(cells[9,1][1],"restart")
            self.assertEqual(cells[4,1][2]["right"],"nil")
            self.assertEqual(cells[4,2][2]["left"],"nil")
            self.assertEqual(cells[5,2][2]["left"],"single")
            self.assertEqual(cells[5,2][2]["top"],"single")
            cells = render("sample_both","both")
            self.assertEqual(cells[3,1][:2], (2,"restart"))
            self.assertEqual(cells[4,1][:2], (2,"continue"))
            self.assertEqual(cells[3,3][0],3)
            self.assertEqual(cells[3,3][2]["bottom"],"nil")
            self.assertEqual(cells[4,4][2]["top"],"single")
            self.assertEqual(cells[5,1][1],"restart")
            self.assertEqual(cells[6,1][1],"continue")
            cells = render("sample_nodes_band","row")
            self.assertEqual(cells[4,2][0],4)
            self.assertEqual(cells[5,2][1],"restart")
            cells = render("sample_nodes_band","column")
            self.assertEqual(cells[4,2][1],"restart")
            self.assertEqual(cells[7,2][1],"continue")
            cells = render("sample_nodes_band","row","band")
            self.assertTrue(all(v[:2]==(1,None) for (r,c),v in cells.items() if r>=3))

    def test_python(self):
        self.exercise(False)

    @unittest.skipUnless(BIN.is_file() and (os.name=="nt" or "DRILLDOWN_BIN" in os.environ),"native binary required")
    def test_rust(self):
        self.exercise(True)
