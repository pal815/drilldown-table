//! Native DrawingML tables. The empty template supplies only the master, layouts and theme.
use super::*;
use std::io::{Cursor, Read, Write};
use zip::write::SimpleFileOptions;

const EMU: f64 = 914400.;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
fn fill(color: Option<&str>) -> String {
    match color {
        Some(c) => format!(r#"<a:solidFill><a:srgbClr val="{c}"/></a:solidFill>"#),
        None => "<a:noFill/>".into(),
    }
}
fn line(side: &str, b: &Option<String>, t: &Theme) -> String {
    let (w, c) = match b.as_deref() {
        Some(HEAVY) => (19050, Some(t.heavy)),
        Some(_) => (6350, Some(t.grid)),
        None => (3175, None),
    };
    format!(r#"<a:ln{side} w="{w}" cap="flat">{}</a:ln{side}>"#, fill(c))
}
fn slide(
    g: &Grid,
    t: &Theme,
    rows: &[usize],
    context: &BTreeMap<usize, GCell>,
    rec: &RecMap,
) -> String {
    let mut widths = office_widths(g);
    for (j, w) in widths.iter_mut().enumerate() {
        *w = w.max(g.widths.get(&(j + 1)).unwrap_or(&8.43) * 0.095);
    }
    let mut merges = HashMap::new();
    for &(y, x, b, r) in g.merges.iter().chain(&g.soft_merges) {
        for i in y..=b {
            for j in x..=r {
                merges.insert((i, j), (y, x, b, r));
            }
        }
    }
    let scale = (12.5 / widths.iter().sum::<f64>()).min(1.);
    let widths: Vec<_> = widths.iter().map(|w| (w * scale * EMU) as u64).collect();
    let width: u64 = widths.iter().sum();
    let mut table = String::from(
        r#"<a:tbl><a:tblPr><a:tableStyleId>{2D5ABB26-0587-4C30-8999-92F81FD0307C}</a:tableStyleId></a:tblPr><a:tblGrid>"#,
    );
    for w in &widths {
        table += &format!(r#"<a:gridCol w="{w}"/>"#)
    }
    table += "</a:tblGrid>";
    let mut height = 0;
    let default = GCell::default();
    let first = g.freeze.unwrap().0;
    for (i, &r) in rows.iter().enumerate() {
        let h = (if g.g.get(&(r, 1)).is_some_and(|v| v.size >= 13) {
            0.40
        } else {
            0.32
        } * EMU) as u64;
        height += h;
        table += &format!(r#"<a:tr h="{h}">"#);
        for c in 1..=g.nc {
            let (y, x, b, right) = merges.get(&(r, c)).copied().unwrap_or((r, c, r, c));
            let cell = if i + 1 == first && context.contains_key(&c) {
                &context[&c]
            } else {
                g.g.get(&(r, c)).unwrap_or(&default)
            };
            let mut attrs = String::new();
            if x < c {
                attrs += r#" hMerge="1""#
            } else if right > x {
                attrs += &format!(r#" gridSpan="{}""#, right - x + 1)
            }
            if y < r {
                attrs += r#" vMerge="1""#
            } else if b > y {
                attrs += &format!(r#" rowSpan="{}""#, b - y + 1)
            }
            let align = match cell.halign.as_deref() {
                Some("right") => "r",
                Some("center") => "ctr",
                _ => "l",
            };
            let anchor = if cell.top_align { "t" } else { "ctr" };
            let text = if x == c && y == r {
                cell.text.as_str()
            } else {
                ""
            };
            let pts = cell.size * 100;
            let bold = cell.bold as usize;
            let (top, left, rt, bottom) = region_border(rec, y, x, b, right);
            let borders = line("L", &left, t)
                + &line("R", &rt, t)
                + &line("T", &top, t)
                + &line("B", &bottom, t);
            let fg = fill(Some(&cell.color));
            let bg = fill(cell.fill.as_deref());
            let text = quick_xml::escape::escape(text);
            table += &format!(
                r#"<a:tc{attrs}><a:txBody><a:bodyPr wrap="square"><a:normAutofit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn="{align}"/><a:r><a:rPr lang="ko-KR" sz="{pts}" b="{bold}">{fg}<a:latin typeface="{FONT}"/><a:ea typeface="{FONT}"/></a:rPr><a:t>{text}</a:t></a:r></a:p></a:txBody><a:tcPr marL="36576" marR="36576" marT="9144" marB="9144" anchor="{anchor}">{borders}{bg}</a:tcPr></a:tc>"#
            )
        }
        table += "</a:tr>";
    }
    table += "</a:tbl>";
    format!(
        r#"<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{REL}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="드릴다운 표"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="365760" y="365760"/><a:ext cx="{width}" cy="{height}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">{table}</a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>"#
    )
}
pub fn render(g: &Grid, path: &str, t: &Theme, o: &str) -> Result<(), Box<dyn Error>> {
    if g.nc > 22 {
        return Err("PowerPoint는 최대 22열입니다. Excel을 선택하세요.".into());
    }
    let mut src = zip::ZipArchive::new(Cursor::new(include_bytes!("blank.pptx").as_slice()))?;
    let mut dst = zip::ZipWriter::new(fs::File::create(path)?);
    let options = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
    let first = g.freeze.unwrap().0;
    let mut rels = String::new();
    let mut ids = String::new();
    let mut types = String::new();
    let rec = reconcile(g);
    let mut context = BTreeMap::new();
    let chunk = 21 - first;
    for (k, start) in (first..=g.nr).step_by(chunk).enumerate() {
        let n = k + 1;
        let end = (start + chunk - 1).min(g.nr);
        let rows: Vec<_> = (1..first).chain(start..=end).collect();
        let mut carry = BTreeMap::new();
        if o != "column" {
            for r in start..=end {
                if let Some((c, v)) = (1..=g.nc).find_map(|c| {
                    g.g.get(&(r, c))
                        .filter(|v| !v.text.is_empty())
                        .map(|v| (c, v))
                }) {
                    context.retain(|k, _| *k < c);
                    if r == start {
                        carry = context.clone()
                    }
                    context.insert(c, v.clone());
                }
            }
        }
        dst.start_file(format!("ppt/slides/slide{n}.xml"), options)?;
        dst.write_all(slide(g, t, &rows, &carry, &rec).as_bytes())?;
        dst.start_file(format!("ppt/slides/_rels/slide{n}.xml.rels"), options)?;
        write!(
            dst,
            r#"<Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{REL}/slideLayout" Target="../slideLayouts/slideLayout7.xml"/></Relationships>"#
        )?;
        rels += &format!(
            r#"<Relationship Id="slide{n}" Type="{REL}/slide" Target="slides/slide{n}.xml"/>"#
        );
        ids += &format!(r#"<p:sldId id="{}" r:id="slide{n}"/>"#, 255 + n);
        types += &format!(
            r#"<Override PartName="/ppt/slides/slide{n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>"#
        )
    }
    for i in 0..src.len() {
        let mut file = src.by_index(i)?;
        let name = file.name().to_string();
        let (tag, add) = match name.as_str() {
            "ppt/presentation.xml" => (
                "</p:sldMasterIdLst>",
                format!("</p:sldMasterIdLst><p:sldIdLst>{ids}</p:sldIdLst>"),
            ),
            "ppt/_rels/presentation.xml.rels" => {
                ("</Relationships>", rels.clone() + "</Relationships>")
            }
            "[Content_Types].xml" => ("</Types>", types.clone() + "</Types>"),
            _ => {
                dst.raw_copy_file(file)?;
                continue;
            }
        };
        let mut xml = String::new();
        file.read_to_string(&mut xml)?;
        dst.start_file(name, options)?;
        dst.write_all(xml.replace(tag, &add).as_bytes())?;
    }
    dst.finish()?;
    Ok(())
}
