mod band;
mod check;
mod input;
mod slides;
use serde::Serialize;
use serde_json::{json, Map, Number, Value};
use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::env;
use std::error::Error;
use std::fs;
use std::path::Path;

const FONT: &str = "맑은 고딕";
const C_NAVY: &str = "1F3864";
const HEAD_FILL: &str = "D6E0F2";
const SUB_FILL: &str = "EDF2FA";
const C_WHITE: &str = "FFFFFF";
const C_GRID: &str = "C9D2E0";
const C_HEAVY: &str = "404040";
const C_TEXT: &str = "1A1A1A";
const C_MUTE: &str = "44546A";
const THIN: &str = "thin";
const HEAVY: &str = "medium";

#[derive(Clone, Copy)]
struct Al {
    h: &'static str,
    ind: usize,
    wrap: bool,
}

const A_CENTER: Al = Al {
    h: "center",
    ind: 0,
    wrap: true,
};
const A_LEFT: Al = Al {
    h: "left",
    ind: 0,
    wrap: true,
};
const A_RIGHT: Al = Al {
    h: "right",
    ind: 0,
    wrap: false,
};
const A_LEFT_IND: Al = Al {
    h: "left",
    ind: 1,
    wrap: false,
};

#[derive(Clone)]
struct Theme {
    navy: Option<&'static str>,
    head: Option<&'static str>,
    sub: Option<&'static str>,
    white: &'static str,
    text: &'static str,
    mute: &'static str,
    grid: &'static str,
    heavy: &'static str,
}

fn theme(name: &str) -> Result<Theme, Box<dyn Error>> {
    match name {
        "color" => Ok(Theme {
            navy: Some(C_NAVY),
            head: Some(HEAD_FILL),
            sub: Some(SUB_FILL),
            white: C_WHITE,
            text: C_TEXT,
            mute: C_MUTE,
            grid: C_GRID,
            heavy: C_HEAVY,
        }),
        "grey" => Ok(Theme {
            navy: Some("595959"),
            head: Some("D9D9D9"),
            sub: Some("F2F2F2"),
            white: C_WHITE,
            text: "1A1A1A",
            mute: "404040",
            grid: "BFBFBF",
            heavy: "262626",
        }),
        "mono" => Ok(Theme {
            navy: None,
            head: None,
            sub: None,
            white: "000000",
            text: "000000",
            mute: "333333",
            grid: "808080",
            heavy: "000000",
        }),
        _ => Err(format!("theme must be color, grey or mono: {name}").into()),
    }
}

#[derive(Clone, Debug, Serialize)]
struct GCell {
    value: Option<Value>,
    text: String,
    numfmt: Option<String>,
    fill: Option<String>,
    bold: bool,
    size: usize,
    halign: Option<String>,
    indent: usize,
    wrap: bool,
    #[serde(skip_serializing_if = "std::ops::Not::not")]
    top_align: bool,
    color: String,
    top: Option<String>,
    left: Option<String>,
    right: Option<String>,
    bottom: Option<String>,
}

impl Default for GCell {
    fn default() -> Self {
        Self {
            value: None,
            text: String::new(),
            numfmt: None,
            fill: None,
            bold: false,
            size: 10,
            halign: None,
            indent: 0,
            wrap: false,
            top_align: false,
            color: C_TEXT.to_string(),
            top: None,
            left: None,
            right: None,
            bottom: None,
        }
    }
}

#[derive(Clone, Debug)]
struct Grid {
    g: BTreeMap<(usize, usize), GCell>,
    merges: Vec<(usize, usize, usize, usize)>,
    word_merges: Vec<(usize, usize, usize, usize)>,
    soft_merges: Vec<(usize, usize, usize, usize)>,
    widths: BTreeMap<usize, f64>,
    heights: BTreeMap<usize, f64>,
    outline_rows: BTreeMap<usize, usize>,
    outline_cols: BTreeMap<usize, usize>,
    summary_below: Option<bool>,
    summary_right: Option<bool>,
    freeze: Option<(usize, usize)>,
    nr: usize,
    nc: usize,
    depth: Option<usize>,
}

impl Grid {
    fn new() -> Self {
        Self {
            g: BTreeMap::new(),
            merges: Vec::new(),
            word_merges: Vec::new(),
            soft_merges: Vec::new(),
            widths: BTreeMap::new(),
            heights: BTreeMap::new(),
            outline_rows: BTreeMap::new(),
            outline_cols: BTreeMap::new(),
            summary_below: None,
            summary_right: None,
            freeze: None,
            nr: 0,
            nc: 0,
            depth: None,
        }
    }

    fn cell(&mut self, r: usize, c: usize) -> &mut GCell {
        self.nr = self.nr.max(r);
        self.nc = self.nc.max(c);
        self.g.entry((r, c)).or_default()
    }
}

#[derive(Clone, Debug)]
struct Node {
    label: String,
    summary: Option<Vec<Value>>,
    values: Option<Vec<Value>>,
    children: Vec<Node>,
}

fn py_str(v: &Value) -> String {
    match v {
        Value::Null => "None".to_string(),
        Value::Bool(b) => {
            if *b {
                "True".to_string()
            } else {
                "False".to_string()
            }
        }
        Value::Number(n) => n.to_string(),
        Value::String(s) => s.clone(),
        _ => v.to_string(),
    }
}

fn obj<'a>(v: &'a Value, key: &str) -> Option<&'a Value> {
    v.as_object().and_then(|m| m.get(key))
}

fn req<'a>(v: &'a Value, key: &str) -> Result<&'a Value, Box<dyn Error>> {
    obj(v, key).ok_or_else(|| format!("missing key: {key}").into())
}

fn arr<'a>(v: &'a Value, key: &str) -> Result<&'a Vec<Value>, Box<dyn Error>> {
    req(v, key)?
        .as_array()
        .ok_or_else(|| format!("{key} must be an array").into())
}

fn opt_array(v: &Value, key: &str) -> Option<Vec<Value>> {
    obj(v, key).and_then(|x| x.as_array()).cloned()
}

fn label(v: &Value) -> Result<String, Box<dyn Error>> {
    Ok(py_str(req(v, "label")?))
}

fn parse_node(v: &Value) -> Result<Node, Box<dyn Error>> {
    let children = match obj(v, "children").and_then(|x| x.as_array()) {
        Some(items) => {
            let mut out = Vec::new();
            for ch in items {
                out.push(parse_node(ch)?);
            }
            out
        }
        None => Vec::new(),
    };
    Ok(Node {
        label: label(v)?,
        summary: opt_array(v, "summary"),
        values: opt_array(v, "values"),
        children,
    })
}

fn normalize_items(m: &Value) -> Result<Vec<Node>, Box<dyn Error>> {
    let mut out = Vec::new();
    for it in arr(m, "items")? {
        let mut children = Vec::new();
        if let Some(details) = obj(it, "details").and_then(|x| x.as_array()) {
            for d in details {
                children.push(Node {
                    label: label(d)?,
                    summary: None,
                    values: opt_array(d, "values"),
                    children: Vec::new(),
                });
            }
        }
        out.push(Node {
            label: label(it)?,
            summary: opt_array(it, "summary"),
            values: if children.is_empty() {
                opt_array(it, "summary")
            } else {
                None
            },
            children,
        });
    }
    Ok(out)
}

fn nodes_of(m: &Value) -> Result<Vec<Node>, Box<dyn Error>> {
    if let Some(nodes) = obj(m, "nodes").and_then(|x| x.as_array()) {
        let mut out = Vec::new();
        for n in nodes {
            out.push(parse_node(n)?);
        }
        Ok(out)
    } else {
        normalize_items(m)
    }
}

fn max_depth(nodes: &[Node]) -> usize {
    nodes
        .iter()
        .map(|n| {
            if n.children.is_empty() {
                1
            } else {
                1 + max_depth(&n.children)
            }
        })
        .max()
        .unwrap_or(0)
}

fn tree_size(nodes: &[Node]) -> usize {
    nodes
        .iter()
        .map(|n| {
            1 + if n.children.is_empty() {
                0
            } else {
                tree_size(&n.children)
            }
        })
        .sum()
}

fn looks_num(v: &str) -> bool {
    let s = v.trim().replace(',', "").trim_end_matches('%').to_string();
    s.parse::<f64>().is_ok()
}

fn value_number(v: f64) -> Value {
    Number::from_f64(v)
        .map(Value::Number)
        .unwrap_or(Value::Null)
}

fn comma_int(s: &str) -> String {
    let mut sign = "";
    let mut digits = s;
    if let Some(rest) = s.strip_prefix('-') {
        sign = "-";
        digits = rest;
    }
    let mut out = String::new();
    for (i, ch) in digits.chars().rev().enumerate() {
        if i > 0 && i % 3 == 0 {
            out.push(',');
        }
        out.push(ch);
    }
    let body: String = out.chars().rev().collect();
    format!("{sign}{body}")
}

fn comma_number(n: &Number) -> String {
    let s = n.to_string();
    if s.contains(['e', 'E']) {
        return s;
    }
    if let Some((intp, frac)) = s.split_once('.') {
        format!("{}.{}", comma_int(intp), frac)
    } else {
        comma_int(&s)
    }
}

fn disp(value: &Value) -> (Option<Value>, Option<String>, String, Option<String>) {
    match value {
        Value::String(s) => {
            let trimmed = s.trim();
            if let Some(body) = check::percentage(trimmed) {
                {
                    let dec = body
                        .split_once('.')
                        .map(|(_, frac)| frac.chars().count())
                        .unwrap_or(0);
                    let f = format!("{body}e-2").parse::<f64>().unwrap();
                    let fmt = if dec == 0 {
                        "0%".to_string()
                    } else {
                        format!("0.{}%", "0".repeat(dec))
                    };
                    return (
                        Some(value_number(f)),
                        Some(fmt),
                        trimmed.to_string(),
                        Some("right".to_string()),
                    );
                }
            }
            (
                Some(Value::String(s.clone())),
                None,
                s.clone(),
                Some(if looks_num(s) { "right" } else { "left" }.to_string()),
            )
        }
        Value::Bool(b) => (
            Some(Value::Bool(*b)),
            None,
            if *b { "True" } else { "False" }.to_string(),
            Some("left".to_string()),
        ),
        Value::Number(n) => (
            Some(Value::Number(n.clone())),
            Some({
                let places = check::decimal(value).as_bigint_and_exponent().1;
                if places > 15 {
                    "General".into()
                } else if places > 0 {
                    format!("#,##0.{}", "#".repeat(places as usize))
                } else {
                    "#,##0".into()
                }
            }),
            comma_number(n),
            Some("right".to_string()),
        ),
        Value::Null => (None, None, String::new(), None),
        _ => (Some(value.clone()), None, py_str(value), None),
    }
}

fn fmt_cell(cell: &mut GCell, value: &Value) {
    let (v, nf, text, ha) = disp(value);
    cell.value = v;
    cell.numfmt = nf;
    cell.text = text;
    if let Some(h) = ha {
        cell.halign = Some(h);
    }
}

fn lbl<'a>(grid: &'a mut Grid, r: usize, c: usize, label: Option<&Value>) -> &'a mut GCell {
    let cell = grid.cell(r, c);
    if let Some(v) = label {
        if !matches!(v, Value::Null) {
            let s = py_str(v);
            if !s.is_empty() {
                cell.value = Some(match v {
                    Value::String(_) => Value::String(s.clone()),
                    _ => Value::String(s.clone()),
                });
                cell.text = s;
            }
        }
    }
    cell
}

fn lbl_str<'a>(grid: &'a mut Grid, r: usize, c: usize, label: Option<&str>) -> &'a mut GCell {
    let cell = grid.cell(r, c);
    if let Some(s) = label {
        if !s.is_empty() {
            cell.value = Some(Value::String(s.to_string()));
            cell.text = s.to_string();
        }
    }
    cell
}

fn style(
    cell: &mut GCell,
    bold: bool,
    size: usize,
    color: &str,
    fill: Option<&str>,
    align: Option<Al>,
) {
    cell.bold = bold;
    cell.size = size;
    cell.color = color.to_string();
    if let Some(f) = fill {
        cell.fill = Some(f.to_string());
    }
    if let Some(a) = align {
        cell.halign = Some(a.h.to_string());
        cell.indent = a.ind;
        cell.wrap = a.wrap;
    }
}

fn merge(grid: &mut Grid, r1: usize, c1: usize, r2: usize, c2: usize) {
    grid.merges.push((r1, c1, r2, c2));
    grid.cell(r2, c2);
}

fn grid_borders(grid: &mut Grid, r1: usize, c1: usize, r2: usize, c2: usize) {
    for r in r1..=r2 {
        for c in c1..=c2 {
            let cell = grid.cell(r, c);
            cell.top = Some(THIN.to_string());
            cell.left = Some(THIN.to_string());
            cell.right = Some(THIN.to_string());
            cell.bottom = Some(THIN.to_string());
        }
    }
}

fn edges(
    cell: &mut GCell,
    top: Option<&str>,
    left: Option<&str>,
    right: Option<&str>,
    bottom: Option<&str>,
) {
    if let Some(x) = top {
        cell.top = Some(x.to_string());
    }
    if let Some(x) = left {
        cell.left = Some(x.to_string());
    }
    if let Some(x) = right {
        cell.right = Some(x.to_string());
    }
    if let Some(x) = bottom {
        cell.bottom = Some(x.to_string());
    }
}

fn box_edges(
    cell: &mut GCell,
    top: Option<&str>,
    left: Option<&str>,
    right: Option<&str>,
    bottom: Option<&str>,
) {
    cell.top = top.map(str::to_string);
    cell.left = left.map(str::to_string);
    cell.right = right.map(str::to_string);
    cell.bottom = bottom.map(str::to_string);
}

fn clear_left(cell: &mut GCell) {
    cell.left = None;
}

fn titles(grid: &mut Grid, m: &Value, mut r: usize, ncol: usize) -> usize {
    if let Some(v) = obj(m, "title") {
        if !matches!(v, Value::Null) {
            merge(grid, r, 1, r, ncol.max(2));
            let c = lbl(grid, r, 1, Some(v));
            style(c, true, 13, C_TEXT, None, Some(A_LEFT));
            grid.heights.insert(r, 22.0);
            r += 1;
        }
    }
    if let Some(v) = obj(m, "unit") {
        if !matches!(v, Value::Null) {
            merge(grid, r, 1, r, ncol.max(2));
            let c = lbl(grid, r, 1, Some(v));
            style(c, false, 9, C_MUTE, None, Some(A_RIGHT));
            r += 1;
        }
    }
    r
}

fn outer(grid: &mut Grid, r1: usize, c1: usize, r2: usize, c2: usize) {
    for c in c1..=c2 {
        edges(grid.cell(r1, c), Some(HEAVY), None, None, None);
        edges(grid.cell(r2, c), None, None, None, Some(HEAVY));
    }
    for r in r1..=r2 {
        edges(grid.cell(r, c1), None, Some(HEAVY), None, None);
        edges(grid.cell(r, c2), None, None, Some(HEAVY), None);
    }
}

fn vband(grid: &mut Grid, col: usize, b0: usize, b1: usize) {
    if b1 > b0 {
        grid.word_merges.push((b0, col, b1, col));
    }
    box_edges(grid.cell(b0, col), Some(HEAVY), Some(HEAVY), None, None);
    for rr in (b0 + 1)..=b1 {
        box_edges(
            grid.cell(rr, col),
            None,
            Some(HEAVY),
            Some(HEAVY),
            if rr == b1 { Some(HEAVY) } else { None },
        );
    }
}

fn hband(grid: &mut Grid, row: usize, c0: usize, c1: usize) {
    box_edges(grid.cell(row, c0), Some(HEAVY), Some(HEAVY), None, None);
    for cc in (c0 + 1)..=c1 {
        box_edges(
            grid.cell(row, cc),
            Some(HEAVY),
            None,
            if cc == c1 { Some(HEAVY) } else { None },
            Some(HEAVY),
        );
    }
}

fn interp(a: &str, b: &str, t: f64) -> String {
    let aa = a.trim_start_matches('#');
    let bb = b.trim_start_matches('#');
    let mut out = String::new();
    for i in [0, 2, 4] {
        let av = u8::from_str_radix(&aa[i..i + 2], 16).unwrap() as f64;
        let bv = u8::from_str_radix(&bb[i..i + 2], 16).unwrap() as f64;
        out.push_str(&format!("{:02X}", (av + (bv - av) * t).round() as u8));
    }
    out
}

fn level_fill(k: usize, d: usize) -> String {
    if d <= 1 {
        HEAD_FILL.to_string()
    } else {
        interp(HEAD_FILL, SUB_FILL, k.min(d - 1) as f64 / (d - 1) as f64)
    }
}

fn themed(mut grid: Grid, theme_name: &str) -> Result<Grid, Box<dyn Error>> {
    if theme_name == "color" {
        return Ok(grid);
    }
    let t = theme(theme_name)?;
    let d = grid.depth.unwrap_or(2).max(2);
    let mut fmap: HashMap<String, Option<String>> = HashMap::new();
    fmap.insert(C_NAVY.to_string(), t.navy.map(str::to_string));
    for k in 0..d {
        let dst = match (t.head, t.sub) {
            (Some(h), Some(s)) => Some(interp(h, s, k.min(d - 1) as f64 / (d - 1) as f64)),
            _ => None,
        };
        fmap.insert(level_fill(k, d), dst);
    }
    let cmap: HashMap<&str, &str> =
        HashMap::from([(C_WHITE, t.white), (C_TEXT, t.text), (C_MUTE, t.mute)]);
    for cell in grid.g.values_mut() {
        if let Some(fill) = &cell.fill {
            if let Some(new_fill) = fmap.get(fill) {
                cell.fill = new_fill.clone();
            }
        }
        if let Some(new_color) = cmap.get(cell.color.as_str()) {
            cell.color = (*new_color).to_string();
        }
    }
    Ok(grid)
}

fn build_row(grid: &mut Grid, m: &Value) -> Result<(), Box<dyn Error>> {
    let nodes = nodes_of(m)?;
    let attrs = arr(m, "attributes")?;
    let a_len = attrs.len();
    let depth = max_depth(&nodes);
    grid.depth = Some(depth);
    let levels = obj(m, "level_labels").and_then(|x| x.as_array());
    let c0 = 1;
    let c_at0 = 1 + depth;
    let ncol = depth + a_len;
    let r = titles(grid, m, 1, ncol);
    let hdr = r;

    if let Some(levels) = levels {
        for d in 0..depth {
            let s = levels.get(d).map(py_str).unwrap_or_default();
            let c = lbl_str(grid, hdr, c0 + d, Some(&s));
            style(c, true, 10, C_WHITE, Some(C_NAVY), Some(A_LEFT));
        }
    } else {
        let corner = obj(m, "corner_label").map(py_str).unwrap_or_default();
        let c = lbl_str(grid, hdr, c0, Some(&corner));
        style(c, true, 10, C_WHITE, Some(C_NAVY), Some(A_LEFT));
        for d in 1..depth {
            style(
                grid.cell(hdr, c0 + d),
                false,
                10,
                C_TEXT,
                Some(C_NAVY),
                None,
            );
        }
    }
    for (j, attr) in attrs.iter().enumerate() {
        let s = py_str(attr);
        let c = lbl_str(grid, hdr, c_at0 + j, Some(&s));
        style(c, true, 10, C_WHITE, Some(C_NAVY), Some(A_CENTER));
    }

    let mut cur_r = hdr + 1;
    let mut flat: Vec<(usize, usize, usize, bool)> = Vec::new();
    fn emit(
        grid: &mut Grid,
        node: &Node,
        level: usize,
        depth: usize,
        a_len: usize,
        c0: usize,
        c_at0: usize,
        cur_r: &mut usize,
        flat: &mut Vec<(usize, usize, usize, bool)>,
    ) {
        let lcol = c0 + level;
        let is_grp = !node.children.is_empty();
        let is_hdr = level < depth - 1;
        let r0 = *cur_r;
        let sfill = level_fill(level, depth);
        let lcolor = if level == 0 { C_TEXT } else { C_MUTE };
        for cc in c0..lcol {
            let f = level_fill(cc - c0, depth);
            style(grid.cell(r0, cc), false, 10, C_TEXT, Some(&f), None);
        }
        let align = if level == 0 {
            A_LEFT
        } else {
            Al {
                h: "left",
                ind: level,
                wrap: false,
            }
        };
        let c = lbl_str(grid, r0, lcol, Some(&node.label));
        style(c, is_hdr, 10, lcolor, Some(&sfill), Some(align));
        for cc in (lcol + 1)..c_at0 {
            style(grid.cell(r0, cc), is_hdr, 10, C_TEXT, Some(&sfill), None);
        }
        let vals = if is_grp { &node.summary } else { &node.values };
        for j in 0..a_len {
            let cell = grid.cell(r0, c_at0 + j);
            if let Some(vs) = vals {
                if let Some(v) = vs.get(j) {
                    if !matches!(v, Value::Null) {
                        fmt_cell(cell, v);
                    }
                }
            }
            style(cell, is_hdr, 10, C_TEXT, Some(&sfill), None);
        }
        *cur_r += 1;
        if is_grp {
            for ch in &node.children {
                emit(grid, ch, level + 1, depth, a_len, c0, c_at0, cur_r, flat);
            }
        }
        flat.push((level, r0, *cur_r - 1, is_grp));
    }
    for n in &nodes {
        emit(grid, n, 0, depth, a_len, c0, c_at0, &mut cur_r, &mut flat);
    }
    let last = cur_r - 1;

    grid_borders(grid, hdr, c0, last, ncol);
    outer(grid, hdr, c0, last, ncol);
    if levels.is_none() {
        if depth > 1 {
            grid.word_merges.push((hdr, c0, hdr, depth));
        }
        grid.cell(hdr, c0).right = None;
        grid.cell(hdr, c0 + 1).left = None;
    }
    for (level, r0, _r1, is_grp) in &flat {
        if *level < depth - 1 {
            let lcol = c0 + *level;
            for c in lcol..=ncol {
                edges(grid.cell(*r0, c), Some(HEAVY), None, None, None);
            }
            let lo = if *is_grp { lcol + 1 } else { lcol };
            for c in lo..=ncol {
                edges(grid.cell(*r0, c), None, None, None, Some(HEAVY));
            }
        }
    }
    for (level, r0, r1, is_grp) in &flat {
        let lcol = c0 + *level;
        let start = lcol + usize::from(*is_grp);
        if start < depth {
            grid.word_merges.push((*r0, start, *r0, depth));
        }
        if *level < depth - 1 {
            if *is_grp {
                vband(grid, lcol, *r0, *r1);
            } else {
                edges(grid.cell(*r0, lcol), None, Some(HEAVY), None, None);
            }
            clear_left(grid.cell(*r0, lcol + 1));
        } else {
            edges(grid.cell(*r0, lcol), None, Some(HEAVY), None, None);
        }
        if *level >= 1 {
            grid.outline_rows.insert(*r0, *level);
        }
    }
    grid.summary_below = Some(false);
    grid.widths.insert(c0, 12.0);
    for d in 1..depth {
        grid.widths
            .insert(c0 + d, if d == depth - 1 { 14.0 } else { 12.0 });
    }
    for j in 0..a_len {
        grid.widths.insert(c_at0 + j, 12.0);
    }
    grid.freeze = Some((hdr + 1, c_at0));
    Ok(())
}

fn build_column(grid: &mut Grid, m: &Value) -> Result<(), Box<dyn Error>> {
    if obj(m, "nodes").is_some() {
        build_column_ndepth(grid, m)
    } else {
        build_column_2level(grid, m)
    }
}

fn build_column_ndepth(grid: &mut Grid, m: &Value) -> Result<(), Box<dyn Error>> {
    let nodes = nodes_of(m)?;
    let attrs = arr(m, "attributes")?;
    let a_len = attrs.len();
    let depth = max_depth(&nodes);
    grid.depth = Some(depth);
    let levels = obj(m, "level_labels").and_then(|x| x.as_array());
    let c_albl = 1;
    let ncol = 1 + tree_size(&nodes);
    let r = titles(grid, m, 1, ncol);
    let r0 = r;
    let r_data0 = r0 + depth;
    let last_r = r_data0 + a_len - 1;

    if let Some(levels) = levels {
        for k in 0..depth {
            let s = levels.get(k).map(py_str).unwrap_or_default();
            let c = lbl_str(grid, r0 + k, c_albl, Some(&s));
            style(c, true, 10, C_WHITE, Some(C_NAVY), Some(A_LEFT_IND));
        }
    } else {
        merge(grid, r0, c_albl, r0 + depth - 1, c_albl);
        let corner = obj(m, "corner_label").map(py_str).unwrap_or_default();
        let c = lbl_str(grid, r0, c_albl, Some(&corner));
        style(c, true, 10, C_WHITE, Some(C_NAVY), Some(A_CENTER));
    }
    for (i, attr) in attrs.iter().enumerate() {
        let s = py_str(attr);
        let c = lbl_str(grid, r_data0 + i, c_albl, Some(&s));
        style(c, true, 10, C_WHITE, Some(C_NAVY), Some(A_LEFT_IND));
    }

    let mut cur_c = 2;
    let mut flat: Vec<(usize, usize, usize, bool)> = Vec::new();
    fn emit(
        grid: &mut Grid,
        node: &Node,
        level: usize,
        depth: usize,
        a_len: usize,
        r0: usize,
        r_data0: usize,
        cur_c: &mut usize,
        flat: &mut Vec<(usize, usize, usize, bool)>,
    ) {
        let is_grp = !node.children.is_empty();
        let is_hdr = level < depth - 1;
        let c0 = *cur_c;
        let sfill = level_fill(level, depth);
        let lcolor = if level == 0 { C_TEXT } else { C_MUTE };
        for rr in r0..(r0 + level) {
            let f = level_fill(rr - r0, depth);
            style(grid.cell(rr, c0), false, 10, C_TEXT, Some(&f), None);
        }
        let c = lbl_str(grid, r0 + level, c0, Some(&node.label));
        style(
            c,
            is_hdr,
            10,
            lcolor,
            Some(&sfill),
            Some(if level == 0 { A_LEFT } else { A_CENTER }),
        );
        for rr in (r0 + level + 1)..(r0 + depth) {
            style(grid.cell(rr, c0), is_hdr, 10, C_TEXT, Some(&sfill), None);
        }
        let vals = if is_grp { &node.summary } else { &node.values };
        for i in 0..a_len {
            let cell = grid.cell(r_data0 + i, c0);
            if let Some(vs) = vals {
                if let Some(v) = vs.get(i) {
                    if !matches!(v, Value::Null) {
                        fmt_cell(cell, v);
                    }
                }
            }
            style(cell, is_hdr, 10, C_TEXT, Some(&sfill), None);
        }
        *cur_c += 1;
        if is_grp {
            for ch in &node.children {
                emit(grid, ch, level + 1, depth, a_len, r0, r_data0, cur_c, flat);
            }
        }
        let c1 = *cur_c - 1;
        if c1 > c0 {
            grid.soft_merges.push((r0 + level, c0, r0 + level, c1));
            for cc in (c0 + 1)..=c1 {
                style(
                    grid.cell(r0 + level, cc),
                    is_hdr,
                    10,
                    C_TEXT,
                    Some(&sfill),
                    None,
                );
            }
        }
        flat.push((level, c0, c1, is_grp));
    }
    for n in &nodes {
        emit(grid, n, 0, depth, a_len, r0, r_data0, &mut cur_c, &mut flat);
    }
    let last_c = cur_c - 1;

    grid_borders(grid, r0, c_albl, last_r, last_c);
    outer(grid, r0, c_albl, last_r, last_c);
    for cc in c_albl..=last_c {
        edges(grid.cell(r0 + depth - 1, cc), None, None, None, Some(HEAVY));
    }
    for (level, c0, _c1, is_grp) in &flat {
        if *level < depth - 1 {
            let lrow = r0 + *level;
            for rr in lrow..=last_r {
                edges(grid.cell(rr, *c0), None, Some(HEAVY), None, None);
            }
            let lo = if *is_grp { lrow + 1 } else { lrow };
            for rr in lo..=last_r {
                edges(grid.cell(rr, *c0), None, None, Some(HEAVY), None);
            }
        }
    }
    for (level, c0, c1, is_grp) in &flat {
        let lrow = r0 + *level;
        let start = lrow + usize::from(*is_grp);
        if start < r_data0 - 1 {
            grid.word_merges.push((start, *c0, r_data0 - 1, *c0));
        }
        if *level < depth - 1 {
            if *is_grp {
                hband(grid, lrow, *c0, *c1);
            } else {
                edges(grid.cell(lrow, *c0), Some(HEAVY), None, None, None);
            }
            grid.cell(lrow + 1, *c0).top = None;
        } else {
            edges(grid.cell(lrow, *c0), Some(HEAVY), None, None, None);
        }
        if *level >= 1 {
            grid.outline_cols.insert(*c0, *level);
        }
    }
    grid.summary_right = Some(false);
    grid.widths.insert(c_albl, 13.0);
    for cc in 2..=last_c {
        grid.widths.insert(cc, 9.0);
    }
    grid.freeze = Some((r_data0, 2));
    Ok(())
}

fn build_column_2level(grid: &mut Grid, m: &Value) -> Result<(), Box<dyn Error>> {
    let attrs = arr(m, "attributes")?;
    let a_len = attrs.len();
    let c_albl = 1;
    let mut total = 1;
    for it in arr(m, "items")? {
        let summary_count = if !it["summary"].is_null() { 1 } else { 0 };
        let details_count = obj(it, "details")
            .and_then(|x| x.as_array())
            .map(|x| x.len())
            .unwrap_or(0);
        total += summary_count + details_count;
    }
    let r = titles(grid, m, 1, total);
    let r_item = r;
    let r_sub = r + 1;
    let r_data0 = r + 2;

    merge(grid, r_item, c_albl, r_sub, c_albl);
    let corner = obj(m, "corner_label").map(py_str).unwrap_or_default();
    let c = lbl_str(grid, r_item, c_albl, Some(&corner));
    style(c, true, 10, C_WHITE, Some(C_NAVY), Some(A_CENTER));

    let mut c = 2;
    let mut blocks: Vec<(usize, usize, usize)> = Vec::new();
    for it in arr(m, "items")? {
        let c0 = c;
        let summ = opt_array(it, "summary");
        if let Some(summ_vals) = &summ {
            style(
                grid.cell(r_sub, c),
                false,
                10,
                C_TEXT,
                Some(HEAD_FILL),
                None,
            );
            for (i, v) in summ_vals.iter().enumerate() {
                let cell = grid.cell(r_data0 + i, c);
                fmt_cell(cell, v);
                style(cell, true, 10, C_TEXT, Some(HEAD_FILL), None);
            }
            c += 1;
        }
        let sub_first = c;
        if let Some(details) = obj(it, "details").and_then(|x| x.as_array()) {
            for d in details {
                let dlabel = label(d)?;
                let cell = lbl_str(grid, r_sub, c, Some(&dlabel));
                style(cell, false, 10, C_MUTE, Some(SUB_FILL), Some(A_CENTER));
                for (i, v) in opt_array(d, "values")
                    .unwrap_or_default()
                    .iter()
                    .enumerate()
                {
                    let cell = grid.cell(r_data0 + i, c);
                    fmt_cell(cell, v);
                    style(cell, false, 10, C_TEXT, Some(SUB_FILL), None);
                }
                c += 1;
            }
        }
        let c1 = c - 1;
        let it_label = label(it)?;
        for cc in c0..=c1 {
            let text = if cc == c0 {
                Some(it_label.as_str())
            } else {
                None
            };
            let cell = lbl_str(grid, r_item, cc, text);
            style(
                cell,
                true,
                10,
                C_TEXT,
                Some(HEAD_FILL),
                if cc == c0 { Some(A_LEFT) } else { None },
            );
        }
        if c1 > c0 {
            grid.soft_merges.push((r_item, c0, r_item, c1));
        } else if summ.is_some() {
            grid.word_merges.push((r_item, c0, r_sub, c0));
        }
        blocks.push((c0, if summ.is_some() { sub_first } else { c0 }, c1));
    }

    let last_c = c - 1;
    for (i, attr) in attrs.iter().enumerate() {
        let s = py_str(attr);
        let cell = lbl_str(grid, r_data0 + i, c_albl, Some(&s));
        style(cell, true, 10, C_WHITE, Some(C_NAVY), Some(A_LEFT_IND));
    }
    let last_r = r_data0 + a_len - 1;

    grid_borders(grid, r_item, c_albl, last_r, last_c);
    outer(grid, r_item, c_albl, last_r, last_c);
    for cc in c_albl..=last_c {
        edges(grid.cell(r_sub, cc), None, None, None, Some(HEAVY));
    }
    for (c0, sub_first, c1) in &blocks {
        for cc in *c0..=*c1 {
            box_edges(
                grid.cell(r_item, cc),
                Some(HEAVY),
                if cc == *c0 { Some(HEAVY) } else { None },
                if cc == *c1 { Some(HEAVY) } else { None },
                None,
            );
        }
        for rr in r_item..=last_r {
            edges(grid.cell(rr, *c0), None, Some(HEAVY), None, None);
            edges(grid.cell(rr, *c1), None, None, Some(HEAVY), None);
        }
        if *sub_first > *c0 {
            for rr in r_sub..=last_r {
                edges(grid.cell(rr, *sub_first), None, Some(HEAVY), None, None);
            }
            for cc in *sub_first..=*c1 {
                edges(grid.cell(r_sub, cc), Some(HEAVY), None, None, None);
            }
            grid.cell(r_sub, *c0).top = None;
        }
    }
    for cc in 2..=last_c {
        if !blocks.iter().any(|(c0, _, _)| cc == *c0) {
            grid.outline_cols.insert(cc, 1);
        }
    }
    grid.summary_right = Some(false);
    grid.widths.insert(c_albl, 13.0);
    for cc in 2..=last_c {
        grid.widths.insert(cc, 9.0);
    }
    grid.freeze = Some((r_data0, 2));
    Ok(())
}

fn map_get<'a>(v: &'a Value, keys: &[&str]) -> Option<&'a Value> {
    let mut cur = v;
    for key in keys {
        cur = cur.as_object()?.get(*key)?;
    }
    Some(cur)
}

fn sum_values(vals: impl Iterator<Item = Value>) -> Value {
    check::total(vals)
}

fn build_both(grid: &mut Grid, m: &Value) -> Result<(), Box<dyn Error>> {
    let rg = arr(m, "row_groups")?;
    let cg = arr(m, "col_groups")?;
    let data = req(m, "data")?;
    let mut cg_det: HashMap<String, Vec<String>> = HashMap::new();
    for c in cg {
        let lab = label(c)?;
        let details = arr(c, "details")?.iter().map(py_str).collect::<Vec<_>>();
        cg_det.insert(lab, details);
    }
    let c_grp = 1;
    let c_det = 2;
    let ncol = 2 + cg
        .iter()
        .map(|c| 1 + arr(c, "details").map(|x| x.len()).unwrap_or(0))
        .sum::<usize>();
    let r = titles(grid, m, 1, ncol);
    let r_citem = r;
    let r_csub = r + 1;
    let r0 = r + 2;

    let mut ccols: Vec<(usize, String, Option<String>)> = Vec::new();
    let mut col_blocks: Vec<(usize, usize, usize)> = Vec::new();
    let mut c = 3;
    for cgrp in cg {
        let c0 = c;
        let c_label = label(cgrp)?;
        ccols.push((c, c_label.clone(), None));
        c += 1;
        for cd in arr(cgrp, "details")? {
            ccols.push((c, c_label.clone(), Some(py_str(cd))));
            c += 1;
        }
        col_blocks.push((c0, c0 + 1, c - 1));
    }
    let last_c = c - 1;

    merge(grid, r_citem, c_grp, r_csub, c_det);
    let corner = obj(m, "corner_label").map(py_str).unwrap_or_default();
    let cell = lbl_str(grid, r_citem, c_grp, Some(&corner));
    style(cell, true, 10, C_WHITE, Some(C_NAVY), Some(A_CENTER));

    for (cgrp, (c0, _, c1)) in cg.iter().zip(col_blocks.iter()) {
        grid.word_merges.push((r_citem, *c0, r_citem, *c1));
        let lab = label(cgrp)?;
        for cc in *c0..=*c1 {
            let text = if cc == *c0 { Some(lab.as_str()) } else { None };
            let cell = lbl_str(grid, r_citem, cc, text);
            style(cell, true, 10, C_TEXT, Some(HEAD_FILL), Some(A_LEFT));
        }
    }
    for (cidx, _ci, cd) in &ccols {
        if let Some(cd) = cd {
            let cell = lbl_str(grid, r_csub, *cidx, Some(cd));
            style(cell, false, 10, C_MUTE, Some(SUB_FILL), Some(A_CENTER));
        } else {
            style(
                grid.cell(r_csub, *cidx),
                false,
                10,
                C_TEXT,
                Some(HEAD_FILL),
                None,
            );
        }
    }

    let v_fine = |ri: &str, rd: &str, ci: &str, cd: &str| -> Value {
        map_get(data, &[ri, rd, ci, cd])
            .cloned()
            .unwrap_or(Value::Null)
    };
    let v_rd = |ri: &str, rd: &str, ci: &str, cd: &Option<String>| -> Value {
        if let Some(cd) = cd {
            v_fine(ri, rd, ci, cd)
        } else {
            let iter = cg_det
                .get(ci)
                .into_iter()
                .flat_map(|xs| xs.iter())
                .map(|x| v_fine(ri, rd, ci, x));
            sum_values(iter)
        }
    };
    let v_head = |rgrp: &Value, ci: &str, cd: &Option<String>| -> Result<Value, Box<dyn Error>> {
        let ri = label(rgrp)?;
        let iter = arr(rgrp, "details")?
            .iter()
            .map(|rd| v_rd(&ri, &py_str(rd), ci, cd));
        Ok(sum_values(iter))
    };

    let mut r = r0;
    let mut row_blocks: Vec<(usize, usize, Vec<usize>)> = Vec::new();
    for rgrp in rg {
        let b0 = r;
        let rlabel = label(rgrp)?;
        let cell = lbl_str(grid, r, c_grp, Some(&rlabel));
        style(cell, true, 10, C_TEXT, Some(HEAD_FILL), Some(A_LEFT));
        style(grid.cell(r, c_det), true, 10, C_TEXT, Some(HEAD_FILL), None);
        for (cidx, ci, cd) in &ccols {
            let v = v_head(rgrp, ci, cd)?;
            check::number(&v, "합계")?;
            let cell = grid.cell(r, *cidx);
            fmt_cell(cell, &v);
            style(cell, true, 10, C_TEXT, Some(HEAD_FILL), None);
        }
        r += 1;
        let mut det_rows = Vec::new();
        for rd in arr(rgrp, "details")? {
            let rd_s = py_str(rd);
            style(
                grid.cell(r, c_grp),
                false,
                10,
                C_TEXT,
                Some(HEAD_FILL),
                None,
            );
            let cell = lbl_str(grid, r, c_det, Some(&rd_s));
            style(cell, false, 10, C_MUTE, Some(SUB_FILL), Some(A_LEFT_IND));
            for (cidx, ci, cd) in &ccols {
                let v = v_rd(&rlabel, &rd_s, ci, cd);
                check::number(&v, "합계")?;
                let cell = grid.cell(r, *cidx);
                fmt_cell(cell, &v);
                style(cell, false, 10, C_TEXT, Some(SUB_FILL), None);
            }
            det_rows.push(r);
            r += 1;
        }
        row_blocks.push((b0, r - 1, det_rows));
    }
    let last_r = r - 1;

    grid_borders(grid, r_citem, c_grp, last_r, last_c);
    outer(grid, r_citem, c_grp, last_r, last_c);
    for cc in c_grp..=last_c {
        edges(grid.cell(r_csub, cc), None, None, None, Some(HEAVY));
    }
    for (c0, sub_first, c1) in &col_blocks {
        for cc in *c0..=*c1 {
            box_edges(
                grid.cell(r_citem, cc),
                Some(HEAVY),
                if cc == *c0 { Some(HEAVY) } else { None },
                if cc == *c1 { Some(HEAVY) } else { None },
                None,
            );
        }
        for rr in r_citem..=last_r {
            edges(grid.cell(rr, *c0), None, Some(HEAVY), None, None);
        }
        for rr in r_csub..=last_r {
            edges(grid.cell(rr, *sub_first), None, Some(HEAVY), None, None);
        }
        for cc in *sub_first..=*c1 {
            edges(grid.cell(r_csub, cc), Some(HEAVY), None, None, None);
        }
        grid.cell(r_csub, *c0).top = None;
    }
    for (b0, b1, det_rows) in &row_blocks {
        for cc in c_grp..=last_c {
            edges(grid.cell(*b0, cc), Some(HEAVY), None, None, None);
        }
        if !det_rows.is_empty() {
            for cc in c_det..=last_c {
                edges(grid.cell(*b0, cc), None, None, None, Some(HEAVY));
            }
        }
        vband(grid, c_grp, *b0, *b1);
        clear_left(grid.cell(*b0, c_det));
        for rr in det_rows {
            edges(grid.cell(*rr, c_det), None, Some(HEAVY), None, None);
            grid.outline_rows.insert(*rr, 1);
        }
    }
    for (cidx, _ci, cd) in &ccols {
        if cd.is_some() {
            grid.outline_cols.insert(*cidx, 1);
        }
    }
    grid.summary_below = Some(false);
    grid.summary_right = Some(false);
    grid.widths.insert(c_grp, 12.0);
    grid.widths.insert(c_det, 13.0);
    for cc in 3..=last_c {
        grid.widths.insert(cc, 8.5);
    }
    grid.freeze = Some((r0, 3));
    Ok(())
}

fn layout(model: &Value, orientation: &str) -> Result<Grid, Box<dyn Error>> {
    let mut normalized = model.clone();
    for k in ["title", "unit", "corner_label"] {
        if normalized[k].is_null() {
            normalized.as_object_mut().unwrap().remove(k);
        }
    }
    let model = &normalized;
    let mut grid = Grid::new();
    match orientation {
        "row" => build_row(&mut grid, model)?,
        "column" => build_column(&mut grid, model)?,
        "both" => build_both(&mut grid, model)?,
        _ => return Err("orientation must be 'row', 'column' or 'both'".into()),
    }
    Ok(grid)
}

fn dump_ir(grid: &Grid) -> Value {
    let mut cells = Map::new();
    for ((r, c), cell) in &grid.g {
        cells.insert(format!("{r},{c}"), serde_json::to_value(cell).unwrap());
    }
    let map_usize = |m: &BTreeMap<usize, usize>| -> Map<String, Value> {
        m.iter()
            .map(|(k, v)| (k.to_string(), json!(v)))
            .collect::<Map<_, _>>()
    };
    let map_f64 = |m: &BTreeMap<usize, f64>| -> Map<String, Value> {
        m.iter()
            .map(|(k, v)| (k.to_string(), json!(v)))
            .collect::<Map<_, _>>()
    };
    json!({
        "nr": grid.nr,
        "nc": grid.nc,
        "depth": grid.depth,
        "freeze": grid.freeze.map(|(r,c)| vec![r,c]),
        "merges": grid.merges.iter().map(|(a,b,c,d)| vec![*a,*b,*c,*d]).collect::<Vec<_>>(),
        "soft_merges": grid.soft_merges.iter().map(|(a,b,c,d)| vec![*a,*b,*c,*d]).collect::<Vec<_>>(),
        "widths": map_f64(&grid.widths),
        "heights": map_f64(&grid.heights),
        "outline_rows": map_usize(&grid.outline_rows),
        "outline_cols": map_usize(&grid.outline_cols),
        "cells": cells,
    })
}

type RecMap = BTreeMap<
    (usize, usize),
    (
        Option<String>,
        Option<String>,
        Option<String>,
        Option<String>,
    ),
>;

fn weight(v: &Option<String>) -> usize {
    match v.as_deref() {
        Some(THIN) => 1,
        Some(HEAVY) => 2,
        _ => 0,
    }
}

fn heaviest(a: &Option<String>, b: &Option<String>) -> Option<String> {
    if weight(a) >= weight(b) {
        a.clone()
    } else {
        b.clone()
    }
}

fn reconcile(grid: &Grid) -> RecMap {
    let mut rec = BTreeMap::new();
    for (&(r, c), cell) in &grid.g {
        let mut top = cell.top.clone();
        let mut left = cell.left.clone();
        let mut right = cell.right.clone();
        let mut bottom = cell.bottom.clone();
        if let Some(up) = r.checked_sub(1).and_then(|rr| grid.g.get(&(rr, c))) {
            top = heaviest(&top, &up.bottom);
        }
        if let Some(lf) = c.checked_sub(1).and_then(|cc| grid.g.get(&(r, cc))) {
            left = heaviest(&left, &lf.right);
        }
        if let Some(rt) = grid.g.get(&(r, c + 1)) {
            right = heaviest(&right, &rt.left);
        }
        if let Some(dn) = grid.g.get(&(r + 1, c)) {
            bottom = heaviest(&bottom, &dn.top);
        }
        rec.insert((r, c), (top, left, right, bottom));
    }
    rec
}

fn region_border(
    rec: &RecMap,
    r1: usize,
    c1: usize,
    r2: usize,
    c2: usize,
) -> (
    Option<String>,
    Option<String>,
    Option<String>,
    Option<String>,
) {
    let none = (None, None, None, None);
    let tl = rec.get(&(r1, c1)).unwrap_or(&none);
    let tr = rec.get(&(r1, c2)).unwrap_or(&none);
    let bl = rec.get(&(r2, c1)).unwrap_or(&none);
    (tl.0.clone(), tl.1.clone(), tr.2.clone(), bl.3.clone())
}

fn is_dark(hexcolor: &Option<String>) -> bool {
    let Some(h) = hexcolor else {
        return false;
    };
    if h.len() < 6 {
        return false;
    }
    let r = u8::from_str_radix(&h[0..2], 16).unwrap_or(255) as f64;
    let g = u8::from_str_radix(&h[2..4], 16).unwrap_or(255) as f64;
    let b = u8::from_str_radix(&h[4..6], 16).unwrap_or(255) as f64;
    0.299 * r + 0.587 * g + 0.114 * b < 110.0
}

fn load_data(path: &str) -> Result<Value, Box<dyn Error>> {
    let text = fs::read_to_string(path)?;
    let text = text.trim_start_matches('\u{feff}');
    if path.to_lowercase().ends_with(".yaml") || path.to_lowercase().ends_with(".yml") {
        Ok(serde_yaml::from_str::<check::Unique>(text)?.0)
    } else {
        Ok(serde_json::from_str::<check::Unique>(text)?.0)
    }
}

fn cell_display(cell: &GCell) -> String {
    if let Some(v) = &cell.value {
        match v {
            Value::String(s) => s.clone(),
            Value::Number(_) => cell.text.clone(),
            Value::Bool(b) => {
                if *b {
                    "TRUE".to_string()
                } else {
                    "FALSE".to_string()
                }
            }
            Value::Null => String::new(),
            _ => cell.text.clone(),
        }
    } else {
        cell.text.clone()
    }
}

fn xl_rgb(hex: &str) -> rust_xlsxwriter::Color {
    rust_xlsxwriter::Color::RGB(u32::from_str_radix(hex.trim_start_matches('#'), 16).unwrap_or(0))
}

fn xl_cell_format(cell: &GCell) -> rust_xlsxwriter::Format {
    use rust_xlsxwriter::{Format, FormatAlign, FormatPattern};
    let mut f = Format::new()
        .set_font_name(FONT)
        .set_font_size(cell.size as f64)
        .set_font_color(xl_rgb(&cell.color));
    if cell.bold {
        f = f.set_bold();
    }
    if let Some(fill) = &cell.fill {
        f = f
            .set_background_color(xl_rgb(fill))
            .set_pattern(FormatPattern::Solid);
    }
    if let Some(nf) = &cell.numfmt {
        f = f.set_num_format(nf);
    }
    f = f.set_align(if cell.top_align {
        FormatAlign::Top
    } else {
        FormatAlign::VerticalCenter
    });
    if let Some(h) = &cell.halign {
        f = match h.as_str() {
            "left" => f.set_align(FormatAlign::Left),
            "center" => f.set_align(FormatAlign::Center),
            "right" => f.set_align(FormatAlign::Right),
            _ => f,
        };

        if cell.indent > 0 {
            f = f.set_indent(cell.indent as u8);
        }
        if cell.wrap {
            f = f.set_text_wrap();
        }
    }
    if cell.text.contains('\n') || cell.text.chars().count() > 28 {
        f = f.set_text_wrap()
    }
    f
}

fn xl_with_borders(
    mut f: rust_xlsxwriter::Format,
    t: &Theme,
    top: &Option<String>,
    left: &Option<String>,
    right: &Option<String>,
    bottom: &Option<String>,
) -> rust_xlsxwriter::Format {
    use rust_xlsxwriter::FormatBorder;
    let kind = |s: &Option<String>| match s.as_deref() {
        Some("thin") => Some(FormatBorder::Thin),
        Some("medium") => Some(FormatBorder::Medium),
        _ => None,
    };
    let col = |s: &Option<String>| {
        if s.as_deref() == Some("medium") {
            xl_rgb(t.heavy)
        } else {
            xl_rgb(t.grid)
        }
    };
    if let Some(b) = kind(top) {
        f = f.set_border_top(b).set_border_top_color(col(top));
    }
    if let Some(b) = kind(left) {
        f = f.set_border_left(b).set_border_left_color(col(left));
    }
    if let Some(b) = kind(right) {
        f = f.set_border_right(b).set_border_right_color(col(right));
    }
    if let Some(b) = kind(bottom) {
        f = f.set_border_bottom(b).set_border_bottom_color(col(bottom));
    }
    f
}

fn render_xlsx(grid: &Grid, path: &str, t: &Theme) -> Result<(), Box<dyn Error>> {
    use rust_xlsxwriter::Workbook;
    let mut workbook = Workbook::new();
    let ws = workbook.add_worksheet();
    ws.set_screen_gridlines(false);
    use unicode_width::UnicodeWidthStr;
    if grid.nc > 16384 || grid.nr > 1048576 {
        return Err("Excel 크기 초과".into());
    }
    let mut widths = grid.widths.clone();
    let anchors: BTreeSet<_> = grid.merges.iter().map(|m| (m.0, m.1)).collect();

    for ((r, c), cell) in &grid.g {
        if !cell.text.is_empty() && !anchors.contains(&(*r, *c)) {
            let units = cell
                .text
                .lines()
                .map(UnicodeWidthStr::width)
                .max()
                .unwrap_or(0)
                + 3
                + cell.indent * 2;
            let w = widths.entry(*c).or_default();
            *w = w.max(units.min(60) as f64);
        }
        let f = xl_with_borders(
            xl_cell_format(cell),
            t,
            &cell.top,
            &cell.left,
            &cell.right,
            &cell.bottom,
        );
        let (row, col) = ((*r - 1) as u32, (*c - 1) as u16);
        match &cell.value {
            Some(Value::Bool(b)) => {
                ws.write_boolean_with_format(row, col, *b, &f)?;
            }
            Some(Value::Number(n)) => {
                ws.write_number_with_format(row, col, n.as_f64().unwrap_or(0.0), &f)?;
            }
            Some(Value::String(s)) => {
                ws.write_string_with_format(row, col, s, &f)?;
            }
            _ => {
                if !cell.text.is_empty() {
                    ws.write_string_with_format(row, col, &cell.text, &f)?;
                } else {
                    ws.write_blank(row, col, &f)?;
                }
            }
        }
    }

    // 병합: 영역 외곽 테두리(top-left.top/left, top-right.right, bottom-left.bottom) + top-left 서식
    for (r1, c1, r2, c2) in &grid.merges {
        let tl = grid.g.get(&(*r1, *c1)).cloned().unwrap_or_default();
        let right = grid
            .g
            .get(&(*r1, *c2))
            .map(|x| x.right.clone())
            .unwrap_or_else(|| tl.right.clone());
        let bottom = grid
            .g
            .get(&(*r2, *c1))
            .map(|x| x.bottom.clone())
            .unwrap_or_else(|| tl.bottom.clone());
        let f = xl_with_borders(xl_cell_format(&tl), t, &tl.top, &tl.left, &right, &bottom);
        let text = cell_display(&tl);
        ws.merge_range(
            (*r1 - 1) as u32,
            (*c1 - 1) as u16,
            (*r2 - 1) as u32,
            (*c2 - 1) as u16,
            &text,
            &f,
        )?;
    }
    for (&row, &level) in &grid.outline_rows {
        for _ in 0..level {
            ws.group_rows((row - 1) as u32, (row - 1) as u32)?;
        }
    }
    for (&col, &level) in &grid.outline_cols {
        for _ in 0..level {
            ws.group_columns((col - 1) as u16, (col - 1) as u16)?;
        }
    }
    ws.group_symbols_above(grid.summary_below == Some(false));
    ws.group_symbols_to_left(grid.summary_right == Some(false));
    for (c, w) in &widths {
        ws.set_column_width((*c - 1) as u16, *w)?;
    }
    for (r, h) in &grid.heights {
        ws.set_row_height((*r - 1) as u32, *h)?;
    }
    if let Some((r, c)) = grid.freeze {
        ws.set_freeze_panes((r - 1) as u32, (c - 1) as u16)?;
    }
    workbook.save(path)?;
    Ok(())
}

fn dx_borders(
    t: &Theme,
    top: &Option<String>,
    left: &Option<String>,
    right: &Option<String>,
    bottom: &Option<String>,
) -> docx_rs::TableCellBorders {
    use docx_rs::{BorderType, TableCellBorder, TableCellBorderPosition, TableCellBorders};
    let spec = |w: &Option<String>| -> Option<(usize, String)> {
        match w.as_deref() {
            Some(THIN) => Some((4, t.grid.to_string())),
            Some(HEAVY) => Some((12, t.heavy.to_string())),
            _ => None,
        }
    };
    let mut b = TableCellBorders::new();
    for (pos, w) in [
        (TableCellBorderPosition::Top, top),
        (TableCellBorderPosition::Left, left),
        (TableCellBorderPosition::Right, right),
        (TableCellBorderPosition::Bottom, bottom),
    ] {
        if let Some((sz, col)) = spec(w) {
            b = b.set(
                TableCellBorder::new(pos)
                    .border_type(BorderType::Single)
                    .size(sz)
                    .color(col),
            );
        } else {
            b = b.set(TableCellBorder::new(pos).border_type(BorderType::Nil));
        }
    }
    b
}

fn office_widths(grid: &Grid) -> Vec<f64> {
    use unicode_width::UnicodeWidthStr;
    let merged: BTreeSet<_> = grid
        .merges
        .iter()
        .chain(&grid.soft_merges)
        .map(|m| (m.0, m.1))
        .collect();
    let mut widths = vec![0.51_f64; grid.nc];
    for (&(r, c), cell) in &grid.g {
        if merged.contains(&(r, c)) {
            continue;
        }
        let units = cell
            .text
            .lines()
            .map(UnicodeWidthStr::width)
            .max()
            .unwrap_or(0) as f64;
        widths[c - 1] = widths[c - 1].max((0.18 + units * 0.092 * cell.size as f64 / 10.).min(5.8));
    }
    widths
}

fn render_docx(grid: &Grid, path: &str, t: &Theme) -> Result<(), Box<dyn Error>> {
    use docx_rs::{
        AlignmentType, Docx, Paragraph, Run, RunFonts, Shading, ShdType, Table, TableCell,
        TableLayoutType, TableRow, VAlignType, WidthType,
    };
    use std::fs::File;

    if grid.nc > 63 {
        return Err("Word 표는 최대 63열입니다. Excel을 선택하세요.".into());
    }
    let rec = reconcile(grid);
    let merges: Vec<(usize, usize, usize, usize)> = grid
        .merges
        .iter()
        .chain(grid.soft_merges.iter())
        .chain(grid.word_merges.iter())
        .cloned()
        .collect();

    // Use one gridSpan per physical row, with vMerge for vertical groups.
    let mut covered: BTreeSet<(usize, usize)> = BTreeSet::new();
    let mut lead_region: BTreeMap<(usize, usize), (usize, usize, usize, usize)> = BTreeMap::new();
    let mut fill_over: BTreeMap<(usize, usize), Option<String>> = BTreeMap::new();
    for &(r1, c1, r2, c2) in &merges {
        let anchor_fill = grid.g.get(&(r1, c1)).and_then(|c| c.fill.clone());
        for r in r1..=r2 {
            lead_region.insert((r, c1), (r1, c1, r2, c2));
            if r != r1 {
                fill_over.insert((r, c1), anchor_fill.clone());
            }
            for c in (c1 + 1)..=c2 {
                covered.insert((r, c));
            }
        }
    }

    let default = GCell::default();
    let mut rows = Vec::new();
    for r in 1..=grid.nr {
        let mut cells = Vec::new();
        for c in 1..=grid.nc {
            if covered.contains(&(r, c)) {
                continue;
            }
            let cell = grid.g.get(&(r, c)).unwrap_or(&default);
            let region = lead_region.get(&(r, c)).copied();
            let fill = fill_over
                .get(&(r, c))
                .cloned()
                .unwrap_or_else(|| cell.fill.clone());

            let (top, left, right, bottom) = if let Some((br1, bc1, br2, bc2)) = region {
                let (t0, l0, mut r0, mut b0) = region_border(&rec, br1, bc1, br2, bc2);
                let first = grid.freeze.unwrap().0;
                // The detail row/column owns the inner corner, not the entire merged edge.
                if br2 > br1 && br1 >= first {
                    r0 = None;
                }
                if bc2 > bc1 && br1 < first - 1 && bc1 > 1 {
                    b0 = None;
                }
                (
                    if r == br1 { t0 } else { None },
                    l0,
                    r0,
                    if r == br2 { b0 } else { None },
                )
            } else {
                let (mut t0, mut l0, mut r0, mut b0) = region_border(&rec, r, c, r, c);
                if is_dark(&cell.fill) {
                    let gf =
                        |rr: usize, cc: usize| grid.g.get(&(rr, cc)).and_then(|x| x.fill.clone());
                    if l0.as_deref() == Some(HEAVY) && c > 1 && !is_dark(&gf(r, c - 1)) {
                        l0 = None;
                    }
                    if r0.as_deref() == Some(HEAVY) && c < grid.nc && !is_dark(&gf(r, c + 1)) {
                        r0 = None;
                    }
                    if t0.as_deref() == Some(HEAVY) && r > 1 && !is_dark(&gf(r - 1, c)) {
                        t0 = None;
                    }
                    if b0.as_deref() == Some(HEAVY) && r < grid.nr && !is_dark(&gf(r + 1, c)) {
                        b0 = None;
                    }
                }
                (t0, l0, r0, b0)
            };

            let show_text = region.map_or(true, |reg| r == reg.0);
            let mut para = Paragraph::new();
            if show_text && !cell.text.is_empty() {
                let mut run = Run::new()
                    .add_text(&cell.text)
                    .fonts(RunFonts::new().east_asia(FONT).ascii(FONT).hi_ansi(FONT))
                    .size((cell.size * 2) as usize)
                    .color(cell.color.clone());
                if cell.bold {
                    run = run.bold();
                }
                para = para.add_run(run);
            }
            if let Some(h) = &cell.halign {
                para = para.align(match h.as_str() {
                    "center" => AlignmentType::Center,
                    "right" => AlignmentType::Right,
                    _ => AlignmentType::Left,
                });
            }

            let mut tc = TableCell::new()
                .add_paragraph(para)
                .vertical_align(if cell.top_align {
                    VAlignType::Top
                } else {
                    VAlignType::Center
                })
                .set_borders(dx_borders(t, &top, &left, &right, &bottom));
            if let Some(f) = &fill {
                tc = tc.shading(
                    Shading::new()
                        .shd_type(ShdType::Clear)
                        .color("auto")
                        .fill(f.clone()),
                );
            }
            if let Some((br1, bc1, br2, bc2)) = region {
                if br2 > br1 {
                    tc = tc.vertical_merge(if r == br1 {
                        docx_rs::VMergeType::Restart
                    } else {
                        docx_rs::VMergeType::Continue
                    });
                    if br1 >= grid.freeze.unwrap().0 {
                        tc = tc.vertical_align(VAlignType::Top);
                    }
                }
                if bc2 > bc1 {
                    tc = tc.grid_span(bc2 - bc1 + 1);
                }
            }
            cells.push(tc);
        }
        rows.push(TableRow::new(cells).cant_split());
    }

    // Reserve enough space for displayed values before distributing spare width.
    let mut raw = office_widths(grid);
    let need: f64 = raw.iter().sum();
    let usable_in = if need > 10.4 {
        15.3
    } else if need > 7.0 {
        10.45
    } else {
        7.0
    };
    let ideal: Vec<_> = raw
        .iter()
        .enumerate()
        .map(|(i, w)| w.max(grid.widths.get(&(i + 1)).unwrap_or(&8.43) * 0.092))
        .collect();
    let slack = ideal.iter().sum::<f64>() - need;
    let frac = if slack > 0. {
        ((usable_in - need) / slack).clamp(0., 1.)
    } else {
        0.
    };
    for (w, best) in raw.iter_mut().zip(ideal) {
        *w += frac * (best - *w)
    }
    let scale = (usable_in / raw.iter().sum::<f64>()).min(1.);
    let grid_dxa: Vec<usize> = raw
        .iter()
        .map(|w| (w * scale * 1440.0).round() as usize)
        .collect();
    let total: usize = grid_dxa.iter().sum();

    let table = Table::new(rows)
        .layout(TableLayoutType::Fixed)
        .set_grid(grid_dxa)
        .width(total, WidthType::Dxa);
    let mut doc = Docx::new().add_table(table);
    if need > 7.0 {
        doc = doc.page_orient(docx_rs::PageOrientationType::Landscape);
        doc = if need > 10.4 {
            doc.page_size(23811, 16838)
        } else {
            doc.page_size(16838, 11906)
        };
    }
    let file = File::create(path)?;
    let mut package = doc.build();
    let xml = String::from_utf8(package.document)?;
    // docx-rs has no repeating-header setting on TableRow.
    let pad = if grid.freeze.unwrap().1 == 1 { 15 } else { 34 };
    package.document=xml.replacen("</w:trPr>","<w:tblHeader/></w:trPr>",grid.freeze.unwrap().0-1)
    .replace("<w:pPr>",r#"<w:pPr><w:spacing w:after="0" w:before="0"/>"#)
    .replace("</w:tblPr>",&format!(r#"<w:tblCellMar><w:top w:w="{pad}" w:type="dxa"/><w:left w:w="75" w:type="dxa"/><w:bottom w:w="{pad}" w:type="dxa"/><w:right w:w="75" w:type="dxa"/></w:tblCellMar></w:tblPr>"#))
    .replace(r#"w:top="1985""#,r#"w:top="792""#).replace(r#"w:bottom="1701""#,r#"w:bottom="792""#)
    .replace(r#"w:right="1701""#,r#"w:right="864""#).replace(r#"w:left="1701""#,r#"w:left="864""#).into_bytes();
    package.pack(file)?;
    Ok(())
}

fn main() -> Result<(), Box<dyn Error>> {
    let mut args: Vec<String> = env::args().skip(1).collect();
    if args.is_empty() || args.iter().any(|x| x == "--help" || x == "-h") {
        println!("drilldown-table [--check|--preview] DATA [OUT] [row|column|both] [color|grey|mono] [corner|band] [--depth 2..8] [--dump-ir]\nDATA: YAML, JSON, XLSX, TSV or - (TSV stdin). OUT: XLSX, DOCX, PPTX. Omit OUT for --check or --preview. --new uses a numbered filename if OUT exists.");
        return if args.is_empty() {
            Err("missing input".into())
        } else {
            Ok(())
        };
    }
    let depth = if let Some(i) = args.iter().position(|x| x == "--depth") {
        args.remove(i);
        let d = args.get(i).ok_or("missing depth")?.parse::<usize>()?;
        args.remove(i);
        if !(2..=8).contains(&d) {
            return Err("분류 열 수는 2~8입니다.".into());
        }
        Some(d)
    } else {
        None
    };
    let preview = args.iter().any(|x| x == "--preview");
    let new_path = args.iter().any(|x| x == "--new");
    args.retain(|x| x != "--preview" && x != "--new");
    let dump = args.iter().any(|x| x == "--dump-ir");
    let check_only = preview || args.iter().any(|x| x == "--check");
    args.retain(|x| x != "--dump-ir" && x != "--check");
    if check_only && !args.is_empty() {
        args.insert(1, String::new())
    }
    if !(2..=5).contains(&args.len()) {
        return Err("인수를 확인하세요. --help".into());
    }
    let data = &args[0];
    let out = Path::new(&args[1]);
    let o = args.get(2).map(String::as_str).unwrap_or("row");
    let name = args.get(3).map(String::as_str).unwrap_or("color");
    let style = args.get(4).map(String::as_str).unwrap_or("corner");
    let t = theme(name)?;
    let model = input::read(data, o, depth)?;
    check::validate(&model, o)?;
    if o != "both" {
        check::warn(&nodes_of(&model)?, arr(&model, "attributes")?, "")
    }
    let mut grid = layout(&model, o)?;
    match style {
        "corner" => grid = themed(grid, name)?,
        "band" if o == "row" && name != "mono" => band::apply(&mut grid, name == "grey"),
        _ => return Err("band는 row와 color 또는 grey만 지원합니다.".into()),
    }
    if dump {
        println!("{}", serde_json::to_string_pretty(&dump_ir(&grid))?);
        return Ok(());
    }
    if preview {
        for r in 1..=grid.nr.min(100) {
            let row: Vec<_> = (1..=grid.nc.min(30))
                .map(|c| {
                    grid.g
                        .get(&(r, c))
                        .map(|v| v.text.replace(['\n', '\r', '\t'], " "))
                        .unwrap_or_default()
                })
                .collect();
            println!("{}", row.join("\t"));
        }
    }
    if check_only {
        println!("OK {} x {}", grid.nr, grid.nc);
        return Ok(());
    }
    if out.exists() && data != "-" && out.canonicalize()? == Path::new(data).canonicalize()? {
        return Err("입력과 출력 파일이 같습니다.".into());
    }
    let ext = out
        .extension()
        .and_then(|x| x.to_str())
        .unwrap_or("")
        .to_lowercase();
    let dir = out
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .unwrap_or(Path::new("."));
    let tmp = tempfile::Builder::new()
        .suffix(&format!(".{ext}"))
        .tempfile_in(dir)?
        .into_temp_path();
    let path = tmp.to_str().ok_or("invalid path")?;
    match ext.as_str() {
        "xlsx" => render_xlsx(&grid, path, &t)?,
        "docx" => render_docx(&grid, path, &t)?,
        "pptx" => slides::render(&grid, path, &t, o)?,
        _ => return Err("출력 확장자는 xlsx, docx, pptx 중 하나입니다.".into()),
    }
    {
        let mut z = zip::ZipArchive::new(fs::File::open(path)?)?;
        z.by_name("[Content_Types].xml")?;
        for i in 0..z.len() {
            std::io::copy(&mut z.by_index(i)?, &mut std::io::sink())?;
        }
    }
    let mut target = out.to_path_buf();
    if new_path {
        let mut pending = tmp;
        let mut i = 1;
        loop {
            match pending.persist_noclobber(&target) {
                Ok(()) => break,
                Err(e) if e.error.kind() == std::io::ErrorKind::AlreadyExists => {
                    pending = e.path;
                    i += 1;
                    target = out.with_file_name(format!(
                        "{}_{}.{}",
                        out.file_stem().unwrap().to_string_lossy(),
                        i,
                        ext
                    ));
                }
                Err(e) => return Err(e.into()),
            }
        }
    } else {
        tmp.persist(out)?;
    }
    println!("saved {}", target.display());
    Ok(())
}
