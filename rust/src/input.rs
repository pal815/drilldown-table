use super::*;
use calamine::{Data, Reader, Xlsx};
use quick_xml::events::Event;
use std::io::Read;
type R<T> = Result<T, Box<dyn Error>>;
type Rows = Vec<Vec<Value>>;

fn tags(
    z: &mut zip::ZipArchive<fs::File>,
    path: &str,
    mut f: impl FnMut(&str, &HashMap<String, String>),
) -> R<()> {
    let mut reader = quick_xml::Reader::from_reader(std::io::BufReader::new(z.by_name(path)?));
    let mut buf = vec![];
    loop {
        match reader.read_event_into(&mut buf)? {
            Event::Start(e) | Event::Empty(e) => {
                let mut a = HashMap::new();
                for x in e.attributes() {
                    let x = x?;
                    a.insert(
                        String::from_utf8(x.key.local_name().into_inner().to_vec())?,
                        x.decode_and_unescape_value(reader.decoder())?.into_owned(),
                    );
                }
                f(std::str::from_utf8(e.local_name().into_inner())?, &a);
            }
            Event::End(e) => f(
                &format!("/{}", std::str::from_utf8(e.local_name().into_inner())?),
                &HashMap::new(),
            ),
            Event::Eof => break,
            _ => (),
        }
        buf.clear()
    }
    Ok(())
}
fn percentages(path: &str, sheet: &str) -> R<BTreeSet<String>> {
    let mut z = zip::ZipArchive::new(fs::File::open(path)?)?;
    let mut cells = BTreeSet::new();
    if z.index_for_name("xl/styles.xml").is_none() {
        return Ok(cells);
    }
    let mut formats = BTreeSet::from(["9".to_string(), "10".into()]);
    let mut xf = false;
    let mut flags = vec![];
    tags(&mut z, "xl/styles.xml", |name, a| match name {
        "numFmt" => {
            if let (Some(id), Some(code)) = (a.get("numFmtId"), a.get("formatCode")) {
                if code
                    .split('"')
                    .step_by(2)
                    .any(|p| p.replace("\\%", "").contains('%'))
                {
                    formats.insert(id.clone());
                }
            }
        }
        "cellXfs" => xf = true,
        "/cellXfs" => xf = false,
        "xf" if xf => flags.push(a.get("numFmtId").is_some_and(|id| formats.contains(id))),
        _ => (),
    })?;
    if !flags.iter().any(|b| *b) {
        return Ok(cells);
    }
    let mut id = None;
    tags(&mut z, "xl/workbook.xml", |n, a| {
        if n == "sheet" && a.get("name").is_some_and(|v| v == sheet) {
            id = a.get("id").cloned()
        }
    })?;
    let mut target = None;
    tags(&mut z, "xl/_rels/workbook.xml.rels", |n, a| {
        if n == "Relationship" && a.get("Id") == id.as_ref() {
            target = a.get("Target").cloned()
        }
    })?;
    let t = target.ok_or("worksheet relationship missing")?;
    let file = if t.starts_with('/') {
        t[1..].to_owned()
    } else {
        format!("xl/{t}")
    };
    tags(&mut z, &file, |n, a| {
        if n == "c" {
            let i = a
                .get("s")
                .and_then(|s| s.parse::<usize>().ok())
                .unwrap_or(0);
            if flags.get(i) == Some(&true) {
                if let Some(r) = a.get("r") {
                    cells.insert(r.clone());
                }
            }
        }
    })?;
    Ok(cells)
}
fn addr(r: usize, mut c: usize) -> String {
    let mut s = String::new();
    while c > 0 {
        c -= 1;
        s.insert(0, (b'A' + (c % 26) as u8) as char);
        c /= 26;
    }
    format!("{s}{r}")
}
fn xlsx(path: &str, both: bool) -> R<Rows> {
    let sheet = if both { "행+열(교차)" } else { "행·열" };
    let mut book: Xlsx<_> = calamine::open_workbook(path)?;
    let formulas = book.worksheet_formula(sheet)?;
    if let Some((r, c, _)) = formulas.used_cells().next() {
        let (y, x) = formulas.start().unwrap_or_default();
        return Err(format!(
            "{} 수식을 값으로 붙여넣으세요.",
            addr(y as usize + r + 1, x as usize + c + 1)
        )
        .into());
    }
    let values = book.worksheet_range(sheet)?;
    let (y, x) = values.end().ok_or("빈 시트")?;
    if (y as u64 + 1) * (x as u64 + 1) > 2000000 {
        return Err("입력 범위가 너무 큽니다.".into());
    }
    let pct = percentages(path, sheet)?;
    let mut rows = vec![vec![Value::Null; x as usize + 1]; y as usize + 1];
    let (y, x) = values.start().unwrap();
    for (i, j, d) in values.used_cells() {
        let r = i + y as usize;
        let c = j + x as usize;
        let coord = addr(r + 1, c + 1);
        rows[r][c] = match d {
            Data::Float(n) if pct.contains(&coord) => json!(format!(
                "{}%",
                (check::decimal(&json!(n)) * 100i32)
                    .normalized()
                    .to_plain_string()
            )),
            Data::Float(n) if n.fract() == 0. && n.abs() < 1e16 => json!(*n as i64),
            Data::Float(n) => json!(n),
            Data::Int(n) => json!(n),
            Data::Bool(b) => json!(b),
            Data::String(s) if !s.trim().is_empty() => json!(s.trim()),
            Data::String(_) | Data::Empty => Value::Null,
            _ => return Err(format!("{coord}: 오류 또는 지원하지 않는 셀 형식입니다.").into()),
        };
    }
    Ok(rows)
}
fn token(s: &str) -> R<Value> {
    if s.is_empty() {
        return Ok(Value::Null);
    }
    let t = s.replace(',', "");
    if s.contains(',') {
        let mut parts = s
            .trim_start_matches(['-', '+'])
            .split('.')
            .next()
            .unwrap()
            .split(',');
        if !(1..=3).contains(&parts.next().unwrap().len())
            || parts.any(|p| p.len() != 3)
            || s.split_once('.').is_some_and(|(_, x)| x.contains(','))
        {
            return Ok(json!(s));
        }
    }
    if let Ok(i) = t.parse::<i64>() {
        return Ok(json!(i));
    }
    if let Ok(f) = t.parse::<f64>() {
        if !f.is_finite() || t.parse::<bigdecimal::BigDecimal>()? != check::decimal(&json!(f)) {
            return Err(format!("정밀도 초과: {s}").into());
        }
        return Ok(json!(f));
    }
    Ok(json!(s))
}
fn summary(s: &str) -> bool {
    matches!(
        s.to_lowercase().as_str(),
        "계" | "합계" | "합" | "소계" | "총계" | "sum" | "total"
    )
}
fn name(v: &Value) -> String {
    if v.is_null() {
        String::new()
    } else {
        py_str(v)
    }
}
fn cross(rows: &[Vec<Value>]) -> R<Value> {
    let mut cols = vec![];
    let mut groups = vec![];
    let mut group = String::new();
    let mut seen = BTreeSet::new();
    for j in 2..rows[4].len() {
        if !rows[4][j].is_null() {
            group = name(&rows[4][j])
        }
        let d = name(&rows[5][j]);
        if group.is_empty()
            || d.is_empty()
            || summary(&d)
            || summary(&group)
            || !seen.insert((group.clone(), d.clone()))
        {
            return Err(format!("{} 열 이름이나 중복을 확인하세요.", addr(6, j + 1)).into());
        }
        add_group(&mut groups, &group, &d);
        cols.push((group.clone(), d))
    }
    let mut rg = vec![];
    let mut data = json!({});
    group.clear();
    for (i, row) in rows.iter().enumerate().skip(6) {
        if row.iter().all(Value::is_null) {
            continue;
        }
        if !row[0].is_null() {
            group = name(&row[0])
        }
        let d = name(&row[1]);
        if group.is_empty()
            || d.is_empty()
            || summary(&d)
            || summary(&group)
            || !data[&group][&d].is_null()
        {
            return Err(format!("{}행 이름이나 중복을 확인하세요.", i + 1).into());
        }
        add_group(&mut rg, &group, &d);
        for (j, (c, cd)) in cols.iter().enumerate() {
            check::number(&row[j + 2], &addr(i + 1, j + 3))?;
            data[&group][&d][c][cd] = row[j + 2].clone()
        }
    }
    Ok(json!({"row_groups":rg,"col_groups":groups,"data":data}))
}
fn add_group(groups: &mut Vec<Value>, g: &str, d: &str) {
    if let Some(entry) = groups.iter_mut().find(|x| x["label"] == g) {
        entry["details"].as_array_mut().unwrap().push(json!(d))
    } else {
        groups.push(json!({"label":g,"details":[d]}))
    }
}
#[derive(Default)]
struct Branch {
    label: String,
    values: Option<Vec<Value>>,
    children: Vec<Branch>,
    explicit: bool,
}
impl Branch {
    fn finish(self) -> R<Value> {
        let mut values = self.values;
        if self.children.is_empty() {
            if self.explicit {
                return Err(format!("{} 세부 항목 누락", self.label).into());
            }
            return Ok(json!({"label":self.label,"values":values}));
        }
        let children = self
            .children
            .into_iter()
            .map(Branch::finish)
            .collect::<R<Vec<_>>>()?;
        if values.as_ref().is_none_or(|v| v.iter().all(Value::is_null)) {
            let vecs: Vec<_> = children
                .iter()
                .map(|x| x.get("summary").unwrap_or(&x["values"]))
                .collect();
            let mut totals = vec![];
            for i in 0..vecs[0].as_array().ok_or("하위 값 누락")?.len() {
                if vecs.iter().all(|x| x[i].is_number()) {
                    let sum = check::total(vecs.iter().map(|x| x[i].clone()));
                    check::number(&sum, "합계")?;
                    totals.push(sum)
                } else {
                    totals.push(Value::Null)
                }
            }
            values = Some(totals)
        }
        Ok(json!({"label":self.label,"summary":values,"children":children}))
    }
}
fn tree(rows: &[Vec<Value>], d: usize) -> R<Value> {
    let mut roots: Vec<Branch> = vec![];
    for (i, row) in rows.iter().enumerate().skip(5) {
        if row.iter().all(Value::is_null) {
            continue;
        }
        let err = format!("{}행 분류명 또는 중복값을 확인하세요.", i + 1);
        let last = row[..d]
            .iter()
            .rposition(|v| !v.is_null())
            .ok_or_else(|| err.clone())?;
        let total = summary(&name(&row[last]));
        let level = last
            .checked_sub(total as usize)
            .ok_or_else(|| err.clone())?;
        let mut siblings = &mut roots;
        for (j, x) in row.iter().enumerate().take(level + 1) {
            let label = name(x);
            if !label.is_empty()
                && (siblings.last().is_none_or(|n| n.label != label) || (d == 2 && j == 1))
            {
                siblings.push(Branch {
                    label,
                    ..Default::default()
                })
            }
            let cur = siblings.last_mut().ok_or_else(|| err.clone())?;
            if j == level {
                if d == 2 && j == 0 && !total && row[d..].iter().all(Value::is_null) {
                    break;
                }
                if cur
                    .values
                    .as_ref()
                    .is_some_and(|v| v.iter().any(|x| !x.is_null()) || d == 2)
                {
                    return Err(err.into());
                }
                cur.values = Some(row[d..].to_vec());
                cur.explicit = total;
                break;
            }
            siblings = &mut cur.children;
        }
    }
    let attrs: Vec<_> = rows[4][d..].iter().map(name).collect();
    if d == 2 {
        let items: Vec<_> = roots
            .into_iter()
            .map(|n| {
                let details: Vec<_> = n
                    .children
                    .into_iter()
                    .map(|ch| json!({"label":ch.label,"values":ch.values}))
                    .collect();
                json!({"label":n.label,"summary":n.values,"details":details})
            })
            .collect();
        Ok(json!({"items":items,"attributes":attrs}))
    } else {
        let nodes = roots
            .into_iter()
            .map(Branch::finish)
            .collect::<R<Vec<_>>>()?;
        Ok(
            json!({"nodes":nodes,"attributes":attrs,"level_labels":rows[4][..d].iter().map(name).collect::<Vec<_>>()}),
        )
    }
}
pub fn read(path: &str, o: &str, depth: Option<usize>) -> R<Value> {
    let both = o == "both";
    let suffix = path.to_lowercase();
    let tsv = path == "-" || suffix.ends_with(".tsv") || suffix.ends_with(".txt");
    let mut rows = if tsv {
        let mut s = String::new();
        if path == "-" {
            std::io::stdin().read_to_string(&mut s)?;
        } else {
            s = fs::read_to_string(path)?
        }
        let mut result = vec![vec![]; 4];
        for row in csv::ReaderBuilder::new()
            .delimiter(b'\t')
            .flexible(true)
            .has_headers(false)
            .from_reader(s.as_bytes())
            .records()
        {
            result.push(
                row?.iter()
                    .map(|x| {
                        if x.trim().is_empty() {
                            Value::Null
                        } else {
                            json!(x.trim())
                        }
                    })
                    .collect(),
            )
        }
        result
    } else if suffix.ends_with(".xlsx") {
        xlsx(path, both)?
    } else {
        return load_data(path);
    };
    let width = rows
        .iter()
        .skip(4)
        .filter_map(|r| r.iter().rposition(|v| !v.is_null()))
        .max()
        .unwrap_or(0)
        + 1;
    if width < 3
        || rows.len() < if both { 7 } else { 6 }
        || width.saturating_mul(rows.len()) > 2000000
    {
        return Err("표 범위와 머리글을 확인하세요.".into());
    }
    for row in &mut rows {
        row.resize(width, Value::Null)
    }
    let depth = if both {
        2
    } else if let Some(d) = depth {
        d
    } else if rows[4][1] == "세부" {
        2
    } else {
        let mut d = 2;
        for row in rows.iter().skip(5) {
            let numeric = |x: &Value| {
                x.is_number()
                    || x.as_str().is_some_and(|s| {
                        s.trim_end_matches('%')
                            .replace(',', "")
                            .parse::<f64>()
                            .is_ok()
                    })
            };
            if row.iter().any(numeric) {
                if let Some(j) = row.iter().rposition(|v| !v.is_null() && !numeric(v)) {
                    d = d.max(j + 1)
                }
            }
        }
        d
    };
    if !both && rows[4].iter().any(Value::is_null) {
        return Err("머리글을 모두 입력하세요.".into());
    }
    if depth >= width || depth > 8 {
        return Err("분류 열 수를 --depth 2..8로 지정하세요.".into());
    }
    if tsv {
        for row in rows.iter_mut().skip(if both { 6 } else { 5 }) {
            for v in &mut row[depth..] {
                if let Some(x) = v.as_str() {
                    *v = token(x)?
                }
            }
        }
    }
    let mut model = if both {
        cross(&rows)?
    } else {
        tree(&rows, depth)?
    };
    for (i, k) in ["title", "unit", "corner_label"].iter().enumerate() {
        if !rows[i][1].is_null() {
            model[k] = json!(name(&rows[i][1]))
        }
    }
    Ok(model)
}
