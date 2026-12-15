import copy
import random
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl
from docx import Document
from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "app"))
import app
import excel_io as io
import drilldown_table as g


class Offline(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name)

    def test_formats(self):
        for path in (ROOT/"examples").glob("*.yaml"):
            m = g.load_data(path)
            for orient in (["both"] if "data" in m else ["row", "column"]):
                for theme in g.THEME:
                    for style in (["corner", "band"] if orient == "row" and theme != "mono" else ["corner"]):
                        with self.subTest(path=path, orient=orient, theme=theme, style=style):
                            grid = g.themed(g.layout(m, orient, style), theme)
                            x, d, p = app.export(m, orient, theme, ["xlsx","docx","pptx"], self.root, "결과", style)
                            wb = openpyxl.load_workbook(x)
                            ws = wb.active
                            self.assertEqual((ws.max_row, ws.max_column), (grid.nr, grid.nc))
                            for key, cell in grid.g.items():
                                if cell.value is not None:
                                    self.assertEqual(ws.cell(*key).value, cell.value)
                            wb.close()
                            table = Document(d).tables[0]
                            self.assertEqual(len(table.rows), grid.nr)
                            pages = Presentation(p)
                            count = grid.freeze[0]-1
                            for slide in pages.slides:
                                shape = slide.shapes[0]
                                self.assertLessEqual(shape.top+shape.height, pages.slide_height)
                                self.assertLessEqual(shape.left+shape.width, pages.slide_width)
                                count += len(shape.table.rows) - grid.freeze[0]+1
                            self.assertEqual(count, grid.nr)

    def test_totals(self):
        rng = random.Random(712)
        m = copy.deepcopy(g.SAMPLE_2D)
        for _ in range(500):
            nums = [rng.randint(-9999,9999) for i in range(4)]
            a,b,c,d = nums
            for rd, values in zip(["국내","해외"], [(a,b),(c,d)]):
                m["data"]["A사업부"][rd]["2023"] = dict(zip(["상반기","하반기"],values))
            t = g.layout(m,"both")
            self.assertEqual([t.cell(r,c).value for r in range(5,8) for c in range(3,6)],
                             [sum(nums),a+c,b+d,a+b,a,b,c+d,c,d])
        self.assertEqual(g.numeric_sum([.1,.2]), .3)

    def test_legacy(self):
        f = self.root/"입력.xlsx"
        io.make_template(f)
        for o, original in [("row",g.SAMPLE),("both",g.SAMPLE_2D)]:
            self.assertEqual(io.read_model(f,o,False),original)
        w = openpyxl.load_workbook(f)
        w.worksheets[0]["C7"] = "=1+1"
        w.save(f)
        with self.assertRaisesRegex(ValueError,"C7"):
            io.read_model(f,"row",False)

    def test_input(self):
        m = io.read_model_from_text('항목\t세부\t값\t비중\t메모\n001\t02\t-1,002.35\t10.20%\t"첫 줄\n둘째 줄"\n\t03\t0\t0%\t=1+2',"row")
        x = self.root/"표.xlsx"
        g.generate(m,x)
        ws = openpyxl.load_workbook(x).active
        self.assertEqual([ws.cell(3,c).value for c in range(2,6)], ["02",-1002.35,.102,"첫 줄\n둘째 줄"])
        self.assertEqual(ws["A2"].value,"001")
        self.assertEqual(ws["D3"].number_format,"0.00%")
        self.assertEqual(ws["C3"].number_format,"#,##0.##")
        self.assertEqual(ws["E4"].data_type,"s")

    def test_deep(self):
        m = io.read_model_from_text("A\tB\tC\tD\n001\t02\t03\t0.1\n\t\t04\t0.2","row",3)
        self.assertEqual(m["nodes"][0]["summary"],[.3])
        g.layout(m)
        for depth in range(2,9):
            n = {"label":"last","values":[42]}
            for i in range(depth-1):
                n = {"label":str(i),"children":[n]}
            for o in ["row","column"]:
                t = g.layout({"nodes":[n],"attributes":["value"]},o)
                self.assertEqual(sum(c.value==42 for c in t.g.values()),1)

    def test_reject(self):
        for text, o in [("a\tb\tc\n\tz\t2","row"), ("a\tb\t\tc\nx\ty\t1\t2","row"),
                        ("a\tb\tc\nx\t계\t0\n\t계\t1","row"),
                        *[("\t\tG\t\nA\tB\tx\ty\n"+row,"both") for row in
                          ["X\tY\t1\t","X\tY\t3\t4\n\tY\t4\t5","X\tY\t10%\t3","X\tY\t#REF!\t2"]]]:
            with self.assertRaises(ValueError):
                io.read_model_from_text(text,o)
        for v in [[], [1,2], [float("inf")], [1234567890123456], ["\x01"]]:
            with self.assertRaises(ValueError):
                g.layout({"nodes":[{"label":"x","values":v}],"attributes":["a"]})
        for ext, line in [(".yaml","x: 1\nx: 2"),(".json",'{"x":1,"x":2}')]:
            f = self.root/("a"+ext)
            f.write_text(line,encoding="utf-8-sig")
            with self.assertRaises(ValueError):
                g.load_data(f)
        f = self.root/"a.yaml"
        f.write_text("codes: [ON, NO, 001, 2024-01-01, null]",encoding="utf-8-sig")
        self.assertEqual(g.load_data(f)["codes"], ["ON","NO","001","2024-01-01",None])

    def test_warning(self):
        m = copy.deepcopy(g.SAMPLE)
        self.assertEqual(list(g.summary_differences(m)), [])
        m["items"][0]["summary"][0] = 0
        warnings = list(g.summary_differences(m))
        self.assertEqual(len(warnings), 1)
        self.assertIn("1,200", warnings[0])
        self.assertEqual(g.layout(m).cell(4,3).value,0)

    def test_summary_only(self):
        m = {"attributes":["값"],"items":[{"label":"합","summary":[9.5]}]}
        for o,style in [("row","corner"),("row","band"),("column","corner")]:
            self.assertEqual(sum(c.value==9.5 for c in g.layout(m,o,style).g.values()),1)

    def test_save(self):
        a = (g.SAMPLE,"row","color",["xlsx"],self.root,"sample")
        path = Path(app.export(*a)[0])
        self.assertNotEqual(app.export(*a)[0],str(path))
        data = path.read_bytes()
        with patch.object(g,"build_workbook",side_effect=OSError("full")):
            with self.assertRaises(OSError):
                g.generate(g.SAMPLE,path)
        self.assertEqual(data,path.read_bytes())
        with patch.object(g,"build_docx",side_effect=OSError("full")):
            with self.assertRaises(OSError):
                app.export(g.SAMPLE,"row","color",["xlsx","docx"],self.root,"partial")
        self.assertFalse(list(self.root.glob("partial*")))

    def test_long(self):
        m = {"attributes":["값"],"items":[{"label":"A","details":[
             {"label":str(j),"values":[j]} for j in range(200)]}]}
        f = self.root/"long.pptx"
        g.generate(m,f)
        slides = Presentation(f).slides
        actual = []
        for slide in slides:
            t = slide.shapes[0].table
            self.assertEqual(t.cell(1,0).text,"A")
            actual.extend(int(r.cells[2].text) for r in list(t.rows)[1:] if r.cells[2].text)
        self.assertEqual(actual,list(range(200)))
        g.generate(m,f.with_suffix(".docx"))
        self.assertEqual(len(Document(f.with_suffix(".docx")).tables[0].rows),202)
