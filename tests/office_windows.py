"""Run in a Windows desktop session. Only generated fixtures are opened."""
import argparse
import json
import subprocess
import sys
import traceback
from pathlib import Path

from win32com.client import DispatchEx

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
import drilldown_table as g


def matrix():
    for f in ("twolevel", "multilevel", "both"):
        m = g.load_data(ROOT / "rust/fixtures/inputs" / (f + ".yaml"))
        for o in (["both"] if f == "both" else ["row", "column"]):
            for t in g.THEME:
                yield f, m, o, t, "corner"
    for t in ("grey", "color"):
        yield "five", g.load_data(ROOT/"examples/sample_nodes_band.yaml"), "row", t, "band"
    yield "single", {"title":"사업부별 합계","attributes":["매출"],"items":[
        {"label":"국내","summary":[123]}, {"label":"해외","summary":[222],"details":[
          {"label":"일본","values":[222]}]}]}, "column","color","corner"
    yield "optional", {"title":"합계 생략", "attributes":["수량"],"items":[
         {"label":"지역","summary":None,"details":[{"label":"서울","values":[5]}]}]}, "column","grey","corner"
    yield "special", {"title":"비율 & 증감 <1>", "attributes":["금액","비중","코드"],
                      "items":[{"label":"=A1","details":[{"label":"001","values":[-12345.678,"10.20%","=1+2"]},
                      {"label":"NO","values":[0,None,"A & B"]}]}]}, "row", "color", "corner"
    yield "long", {"title":"지역별 매출","attributes":["매출"],"items":[{"label":"서울","details":[
          {"label":f"지점{i:03}","values":[i]} for i in range(200)]}]}, "row", "grey", "corner"
    node = {"label":"최하위","values":[12345]}
    for i in range(7):
        node = {"label":f"{7-i}단계","children":[node]}
    yield "deep", {"attributes":["금액"],"nodes":[node]}, "row","color","corner"
    yield "wide", {"attributes":["매출","수량"],"items":[{"label":"그룹","details":[
           {"label":f"M{i:02}","values":[10000+i,i]} for i in range(18)]}]}, "column","color","corner"
    yield "labels", {"attributes":["결과"],"items":[{"label":"수도권 온라인 사업부","details":[
          {"label":"공식몰 신규 가입 고객 대상 특별 프로모션","values":["신규 고객 및 기존 고객"]}]}]}, "row","grey","corner"


def prepare(folder, binary, engines, formats, case):
    cases = {}
    for engine in engines:
        for f,m,o,t,s in matrix():
            if case and f!=case: continue
            stem = "_".join([engine,f,o,t,s])
            source = folder/(stem+".json")
            source.write_text(json.dumps(m,ensure_ascii=False),encoding="utf-8-sig")
            grid = g.themed(g.layout(m,o,s),t)
            for ext in formats:
                path=source.with_suffix("."+ext)
                if engine=="rs":
                    subprocess.run([binary,source,path,o,t,s],check=True,stdout=subprocess.DEVNULL)
                else:
                    g.generate(m,path,o,t,s)
                cases[path]=(grid,o)
    return cases


def normalized(s):
    return str(s).replace("\r\n","\n").replace("\r","\n").replace("\v","\n").strip()


def excel(app,path,grid,o):
    book=app.Workbooks.Open(str(path),UpdateLinks=0,ReadOnly=True,AddToMru=False)
    try:
        sheet=book.Worksheets(1)
        block=sheet.Range(sheet.Cells(1,1),sheet.Cells(grid.nr,grid.nc))
        actual=block.Value2
        assert not block.HasFormula and block.HasFormula is not None, "unexpected formula"
        for (r,c),v in grid.g.items():
            a=actual[r-1][c-1]
            if isinstance(v.value,float):
                assert abs(a-v.value)<1e-12,(r,c,a,v.value)
            else:
                assert a==v.value,(r,c,a,v.value)
            if v.numfmt:
                text=sheet.Cells(r,c).Text
                assert "###" not in text,(r,c,text)
        for levels,axis in [(grid.outline_cols,sheet.Columns),(grid.outline_rows,sheet.Rows)]:
            if levels:
                i=max(levels,key=levels.get)
                assert axis(i).OutlineLevel==levels[i]+1,(i,axis(i).OutlineLevel,levels[i])
        win=book.Windows(1)
        assert (win.SplitRow,win.SplitColumn)==tuple(i-1 for i in grid.freeze), (win.SplitRow,win.SplitColumn,grid.freeze)
        if grid.nr<40 and ("_color_" in path.stem or "_band" in path.stem or "labels" in path.stem):
            sheet.PageSetup.Zoom=False
            sheet.PageSetup.FitToPagesWide=1
            sheet.PageSetup.FitToPagesTall=1
            sheet.ExportAsFixedFormat(0,str(path.with_suffix(".xlsx.pdf")))
        return f"{grid.nr}x{grid.nc}"
    finally:
        book.Close(False)


def word(app,path,grid,o):
    doc=app.Documents.Open(str(path),ConfirmConversions=False,ReadOnly=True,AddToRecentFiles=False,Visible=False,OpenAndRepair=False)
    try:
        assert doc.Tables.Count==1
        tbl=doc.Tables(1)
        assert tbl.Rows.Count==grid.nr,(tbl.Rows.Count,grid.nr)
        text=normalized(tbl.Range.Text)
        for v in grid.g.values():
            if v.text:
                assert normalized(v.text) in text,v.text
        doc.Repaginate()
        pages=doc.ComputeStatistics(2)
        if pages>1:
            # Word disallows indexed Rows access for vertically merged tables.
            from docx import Document
            from docx.oxml.ns import qn
            assert Document(path).tables[0].rows[0]._tr.find(".//"+qn("w:tblHeader")) is not None
        doc.ExportAsFixedFormat(str(path.with_suffix(".docx.pdf")),17)
        return f"{pages} pages"
    finally:
        doc.Close(0)


def powerpoint(app,path,grid,o):
    doc=app.Presentations.Open(str(path),ReadOnly=True,Untitled=False,WithWindow=False)
    try:
        pages=list(g._pages(grid,o))
        assert doc.Slides.Count==len(pages)
        for i,page in enumerate(pages,1):
            slide=doc.Slides(i)
            shape=slide.Shapes(1)
            table=shape.Table
            assert table.Rows.Count==page.nr and table.Columns.Count==page.nc
            assert shape.Top+shape.Height<=doc.PageSetup.SlideHeight+1,("height",i,shape.Height)
            assert shape.Left+shape.Width<=doc.PageSetup.SlideWidth+1,("width",i)
            for (r,c),v in page.g.items():
                if not v.text: continue
                if grid.nr>100 and r not in (1,2,3,page.nr): continue
                cell=table.Cell(r,c).Shape
                tr=cell.TextFrame.TextRange
                assert normalized(tr.Text)==normalized(v.text),(r,c,tr.Text,v.text)
                if tr.BoundWidth>cell.Width+2 or tr.BoundHeight>cell.Height+2:
                    raise AssertionError(("overflow",i,r,c,v.text,round(tr.BoundWidth),round(cell.Width),round(tr.BoundHeight),round(cell.Height)))
            if i in (1,len(pages)):
                slide.Export(str(path.with_suffix(f".{i}.png")),"PNG",1200,675)
        return f"{len(pages)} slides"
    finally:
        doc.Close()


def run():
    p=argparse.ArgumentParser()
    p.add_argument("folder",type=Path)
    p.add_argument("--binary",type=Path,default=ROOT/"bin/windows-x64/drilldown-table.exe")
    p.add_argument("--engines",nargs="+",default=["rs","py"])
    p.add_argument("--formats",nargs="+",default=["xlsx","docx","pptx"])
    p.add_argument("--case",choices=sorted({row[0] for row in matrix()}))
    args=p.parse_args()
    folder=args.folder.resolve()
    folder.mkdir(parents=True,exist_ok=True)
    cases=prepare(folder,args.binary.resolve(),args.engines,args.formats,args.case)
    failed=[]
    for ext,name,fn in [("xlsx","Excel",excel),("docx","Word",word),("pptx","PowerPoint",powerpoint)]:
        if ext not in args.formats: continue
        app=DispatchEx(name+".Application")
        print(name,app.Version,flush=True)
        try:
            if ext!="pptx":
                app.DisplayAlerts=0
                app.AutomationSecurity=3
            for path,(grid,o) in cases.items():
                if path.suffix!="."+ext: continue
                try:
                    result=fn(app,path,grid,o)
                    print("PASS",path.name,result,flush=True)
                except Exception as e:
                    print("FAIL",path.name,repr(e),flush=True)
                    traceback.print_exc()
                    failed.append(path.name)
        finally:
            if ext!="pptx":
                app.Quit()
            # PowerPoint may share the user's instance. Close only test presentations.
            del app
    if failed: raise SystemExit(f"{len(failed)} failures")


if __name__=="__main__":
    run()
