"""Cross-engine tests. Set DRILLDOWN_BIN to test a different native build."""
import json
import os
from pathlib import Path
import random
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile

import openpyxl
from pptx import Presentation
from docx import Document

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "app"), str(ROOT)]
import excel_io
import drilldown_table as g

BIN = Path(os.environ.get("DRILLDOWN_BIN", ROOT/"bin/windows-x64/drilldown-table.exe")).resolve()


@unittest.skipUnless(BIN.is_file() and (os.name=="nt" or "DRILLDOWN_BIN" in os.environ), "native binary required")
class Native(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)

    def cli(self, *args, ok=True, stdin=None):
        p = subprocess.run([BIN,*args],cwd=self.root,input=stdin,encoding="utf-8",capture_output=True,timeout=30)
        self.assertEqual(p.returncode,0 if ok else 1,(args,p.stderr))
        return p

    def ir(self, f, o="row", t="color", s="corner", *args):
        return json.loads(self.cli(f,"unused",o,t,s,"--dump-ir",*args).stdout)

    def test_ir(self):
        fixtures = ROOT/"rust/fixtures"
        for path in (fixtures/"ir").glob("*.json"):
            f,o,t = path.stem.split("_")
            self.assertEqual(self.ir(fixtures/"inputs"/(f+".yaml"),o,t),json.loads(path.read_bytes()))

    def test_inputs(self):
        x = self.root/"양식.xlsx"
        excel_io.make_template(x)
        for o in ["row","column","both"]:
            self.assertEqual(self.ir(x,o),self.ir(ROOT/"examples"/("sample_both.yaml" if o=="both" else "sample_column.yaml"),o))
        wb=openpyxl.load_workbook(x)
        sheet=wb.worksheets[0]
        sheet["E6"]=0.2125
        sheet["E6"].number_format="0.00%"
        wb.save(x)
        self.assertEqual(self.ir(x)["cells"]["4,5"]["text"],"21.25%")
        sheet["C6"]="=SUM(C7:C10)"
        wb.save(x)
        self.assertIn("C6",self.cli("--check",x,ok=False).stderr)
        text="지역\t분류\t번호\t금액\t비율\n서울\tA\t001\t1,000.1\t2%\n\t\t002\t-0.2\t3%"
        f=self.root/"표.tsv"
        f.write_text(text,encoding="utf-8-sig")
        cells=self.ir(f,"row","grey","band","--depth","3")["cells"]
        self.assertEqual(cells["2,4"]["value"],999.9)
        self.assertIsNone(cells["2,5"]["value"])
        self.assertEqual(cells["4,3"]["text"],"001")
        self.assertIn("999.9",self.cli("--preview","-","--depth","3",stdin=text).stdout)

    def test_bad(self):
        for ext,text in [("json",'{"x":1,"x":2}'),("yaml","x: 1\nx: 2"),
                         ("yaml","attributes: [a]\nnodes: [{label: x, values: [.nan]}]"),
                         ("yaml","attributes: [a]\nnodes: [{label: x, values: [1, 2]}]"),
                         ("yaml","attributes: [a]\nnodes: [{label: x, values: [1234567890123456]}]")]:
            f=self.root/("case."+ext)
            f.write_text(text,encoding="utf-8")
            self.cli("--check",f,ok=False)
        for text in ["r\td\ta\n\tx\t1","r\td\ta\nx\t계\t2\n\t계\t3","a\tb\t\tc\nx\ty\t1\t2"]:
            self.cli("--check","-",stdin=text,ok=False)
        for suffix in ["x\ty\t1\t","x\ty\t1\t2\n\ty\t3\t4","x\ty\t4%\t0"]:
            self.cli("--check","-","both",stdin="\t\tG\t\nA\tB\tx\ty\n"+suffix,ok=False)
        f=ROOT/"examples/sample_column.yaml"
        self.cli("--check",f,"column","grey","band",ok=False)
        self.cli("--check",f,"row","mono","band",ok=False)

    def test_column_null_summary(self):
        f=self.root/"empty.json"
        f.write_text(json.dumps({"title":"title","attributes":["v"],"items":[
            {"label":"a","summary":None,"details":[{"label":"b","values":[3]}]}]}))
        ir=self.ir(f,"column")
        self.assertEqual(ir["nc"],2)
        self.assertEqual(ir["merges"][0],[1,1,1,2])

    def test_cross(self):
        rng=random.Random(51)
        f=self.root/"cross.json"
        # 500 independent 2x2 blocks in one workbook
        m={"row_groups":[],"col_groups":[{"label":"G","details":["a","b"]}],"data":{}}
        expected=[]
        for i in range(500):
            k=str(i)
            m["row_groups"].append({"label":k,"details":["A","B"]})
            a,b,c,d=[rng.randint(-99999,99999) for _ in range(4)]
            m["data"][k]={"A":{"G":{"a":a/100,"b":b/100}},"B":{"G":{"a":c/100,"b":d/100}}}
            expected.append([a+b+c+d,a+c,b+d,a+b,a,b,c+d,c,d])
        f.write_text(json.dumps(m))
        cells=self.ir(f,"both")["cells"]
        for i,vals in enumerate(expected):
            self.assertEqual([cells[f"{3+i*3+r},{c}"]["value"] for r in range(3) for c in range(3,6)],
                             [v/100 for v in vals])

    def test_files(self):
        f=ROOT/"examples/sample_nodes_band.yaml"
        for ext in ["xlsx","docx","pptx"]:
            out=self.root/("test."+ext)
            result=self.cli(f,out,"row","grey","band")
            self.assertIn("CHECK",result.stderr)
            with ZipFile(out) as z:
                self.assertIsNone(z.testzip())
            original=out.read_bytes()
            self.cli(f,out,"row","grey","band","--new")
            self.assertTrue((self.root/("test_2."+ext)).is_file())
            self.cli(f,out,"both",ok=False)
            self.assertEqual(out.read_bytes(),original)
            if ext=="xlsx":
                ws=openpyxl.load_workbook(out).active
                self.assertEqual(ws.freeze_panes,"A4")
                self.assertEqual(ws["A4"].alignment.vertical,"top")
            if ext=="docx":
                self.assertEqual(len(Document(out).tables[0].rows),22)
            if ext=="pptx":
                self.assertEqual(len(Presentation(out).slides),2)

    def test_long(self):
        f=self.root/"long.json"
        f.write_text(json.dumps({"attributes":["v"],"items":[{"label":"A","details":[
            {"label":str(i),"values":[i]} for i in range(200)]}]}))
        out=self.root/"long.pptx"
        self.cli(f,out)
        actual=[]
        for slide in Presentation(out).slides:
            table=slide.shapes[0].table
            self.assertEqual(table.cell(1,0).text,"A")
            actual.extend(int(r.cells[2].text) for r in list(table.rows)[1:] if r.cells[2].text)
        self.assertEqual(actual,list(range(200)))
