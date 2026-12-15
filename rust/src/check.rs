use super::*;
use bigdecimal::{BigDecimal, ToPrimitive};
use serde::{
    de::{Error as DeError, MapAccess, SeqAccess, Visitor},
    Deserialize, Deserializer,
};
use std::fmt;

pub struct Unique(pub Value);
impl<'de> Deserialize<'de> for Unique {
    fn deserialize<D: Deserializer<'de>>(d: D) -> Result<Self, D::Error> {
        struct Strict;
        impl<'de> Visitor<'de> for Strict {
            type Value = Unique;
            fn expecting(&self, f: &mut fmt::Formatter) -> fmt::Result {
                f.write_str("table data")
            }
            fn visit_map<M: MapAccess<'de>>(self, mut m: M) -> Result<Unique, M::Error> {
                let mut out = Map::new();
                while let Some(Unique(key)) = m.next_key()? {
                    let k = key
                        .as_str()
                        .ok_or_else(|| M::Error::custom("키에는 따옴표를 사용하세요."))?;
                    if out.contains_key(k) {
                        return Err(M::Error::custom(format!("중복 키: {k}")));
                    }
                    out.insert(k.into(), m.next_value::<Unique>()?.0);
                }
                Ok(Unique(Value::Object(out)))
            }
            fn visit_seq<S: SeqAccess<'de>>(self, mut s: S) -> Result<Unique, S::Error> {
                let mut out = vec![];
                while let Some(Unique(v)) = s.next_element()? {
                    out.push(v)
                }
                Ok(Unique(Value::Array(out)))
            }
            fn visit_unit<E: DeError>(self) -> Result<Unique, E> {
                Ok(Unique(Value::Null))
            }
            fn visit_str<E: DeError>(self, x: &str) -> Result<Unique, E> {
                Ok(Unique(json!(x)))
            }
            fn visit_bool<E: DeError>(self, x: bool) -> Result<Unique, E> {
                Ok(Unique(json!(x)))
            }
            fn visit_i64<E: DeError>(self, x: i64) -> Result<Unique, E> {
                Ok(Unique(json!(x)))
            }
            fn visit_u64<E: DeError>(self, x: u64) -> Result<Unique, E> {
                Ok(Unique(json!(x)))
            }
            fn visit_f64<E: DeError>(self, x: f64) -> Result<Unique, E> {
                if !x.is_finite() {
                    return Err(E::custom("유한한 숫자가 필요합니다."));
                }
                Ok(Unique(json!(x)))
            }
        }
        d.deserialize_any(Strict)
    }
}

pub fn decimal(v: &Value) -> BigDecimal {
    v.to_string().parse().expect("validated decimal")
}
pub fn total(vals: impl Iterator<Item = Value>) -> Value {
    let mut sum = BigDecimal::default();
    for x in vals {
        if !x.is_number() {
            return Value::Null;
        }
        sum += decimal(&x);
    }
    if sum.is_integer() {
        if let Some(i) = sum.to_i64() {
            return json!(i);
        }
    }
    let n = sum.to_string().parse::<f64>().unwrap_or(f64::NAN);
    if !n.is_finite() || n.to_string().parse::<BigDecimal>().ok() != Some(sum) {
        return Value::Null;
    }
    json!(n)
}
pub fn number(v: &Value, p: &str) -> Result<(), String> {
    let x = v
        .as_f64()
        .ok_or_else(|| format!("{p}: 숫자가 필요합니다. 빈칸이나 문자는 합산할 수 없습니다."))?;
    if x != 0.0
        && (!(2.23e-308..=9.99e307).contains(&x.abs()) || decimal(v).normalized().digits() > 15)
    {
        return Err(format!(
            "{p}: Excel 숫자 범위 또는 유효숫자 15자리를 초과합니다."
        ));
    }
    Ok(())
}
fn text(v: &Value, p: &str, required: bool) -> Result<(), String> {
    let s = v
        .as_str()
        .ok_or_else(|| format!("{p}: 문자열이 필요합니다."))?;
    if (required && s.trim().is_empty())
        || s.encode_utf16().count() > 32767
        || s.chars().any(|c| {
            matches!(c, '\u{fffe}' | '\u{ffff}') || c < ' ' && !matches!(c, '\t' | '\r' | '\n')
        })
    {
        return Err(format!("{p}: 빈 이름, 길이 또는 제어 문자를 확인하세요."));
    }
    Ok(())
}
fn list<'a>(v: &'a Value, p: &str) -> Result<&'a Vec<Value>, String> {
    v.as_array()
        .filter(|a| !a.is_empty())
        .ok_or_else(|| format!("{p}: 비어 있지 않은 목록이 필요합니다."))
}
fn vector(v: &Value, p: &str, a: usize) -> Result<(), String> {
    let values = list(v, p)?;
    if values.len() != a {
        return Err(format!(
            "{p}: 값이 {a}개 필요합니다. 빈칸은 null로 표시하세요."
        ));
    }
    for (i, x) in values.iter().enumerate() {
        let pos = format!("{p} [{}]", i + 1);
        match x {
            Value::Null | Value::Bool(_) => (),
            Value::String(s) => {
                text(x, &pos, false)?;
                if let Some(raw) = percentage(s) {
                    let n = format!("{raw}e-2")
                        .parse::<f64>()
                        .map_err(|_| pos.clone())?;
                    if !n.is_finite() || (n == 0. && raw.bytes().any(|b| matches!(b, b'1'..=b'9')))
                    {
                        return Err(pos);
                    }
                    number(&json!(n), &pos)?;
                }
            }
            _ => number(x, &pos)?,
        }
    }
    Ok(())
}
pub fn percentage(s: &str) -> Option<&str> {
    let v = s.trim().strip_suffix('%')?;
    let mut parts = v.strip_prefix('-').unwrap_or(v).split('.');
    let digits = |x: &str| !x.is_empty() && x.bytes().all(|b| b.is_ascii_digit());
    if !digits(parts.next()?) || parts.next().is_some_and(|x| !digits(x)) || parts.next().is_some()
    {
        return None;
    }
    Some(v)
}
fn walk(v: &Value, path: &str, d: usize, a: usize, items: bool) -> Result<usize, String> {
    if d > 8 {
        return Err(format!("{path}: 최대 8단계까지 지원합니다."));
    }
    let mut depth = d;
    for (i, n) in list(v, path)?.iter().enumerate() {
        let p = format!("{path}[{}]", i + 1);
        text(&n["label"], &p, true)?;
        let p = format!("{p} {}", n["label"]);
        if items && d == 1 {
            if n.get("children").is_some() || !n["values"].is_null() {
                return Err(p);
            }
            if !n["summary"].is_null() {
                vector(&n["summary"], &p, a)?
            }
            if n["summary"].is_null() || n.get("details").is_some_and(|x| x != &json!([])) {
                depth = depth.max(walk(&n["details"], &p, d + 1, a, true)?)
            }
        } else if !n["children"].is_null() {
            if items || !n["values"].is_null() || n.get("details").is_some() {
                return Err(p);
            }
            if !n["summary"].is_null() {
                vector(&n["summary"], &p, a)?
            }
            depth = depth.max(walk(&n["children"], &p, d + 1, a, false)?);
        } else {
            if !n["summary"].is_null() || n.get("details").is_some() {
                return Err(p);
            }
            vector(&n["values"], &p, a)?;
        }
    }
    Ok(depth)
}
fn axis<'a>(v: &'a Value, p: &str) -> Result<BTreeMap<&'a str, BTreeSet<&'a str>>, String> {
    let mut m = BTreeMap::new();
    for g in list(v, p)? {
        text(&g["label"], p, true)?;
        let k = g["label"].as_str().unwrap();
        let mut sub = BTreeSet::new();
        for d in list(&g["details"], k)? {
            text(d, k, true)?;
            if !sub.insert(d.as_str().unwrap()) {
                return Err(format!("{p}/{k}: 중복 {d}"));
            }
        }
        if g.as_object().unwrap().len() != 2 || m.insert(k, sub).is_some() {
            return Err(format!("{p}: 중복 또는 잘못된 그룹 {k}"));
        }
    }
    Ok(m)
}
fn count(v: &Value, n: usize, p: &str) -> Result<(), String> {
    if v.as_object().map(Map::len) != Some(n) {
        return Err(format!("{p}: 누락되거나 추가된 항목이 있습니다."));
    }
    Ok(())
}
pub fn validate(m: &Value, o: &str) -> Result<(), String> {
    for key in ["title", "unit", "corner_label"] {
        if !m[key].is_null() {
            text(&m[key], key, false)?
        }
    }
    let cross = ["data", "row_groups", "col_groups"];
    if o == "both" {
        if ["items", "nodes", "attributes"]
            .iter()
            .any(|k| m.get(k).is_some())
        {
            return Err("교차표 형식을 확인하세요.".into());
        }
        let rows = axis(&m["row_groups"], "row_groups")?;
        let cols = axis(&m["col_groups"], "col_groups")?;
        let data = &m["data"];
        count(data, rows.len(), "data")?;
        for (r, details) in rows {
            count(&data[r], details.len(), r)?;
            for rd in details {
                let line = &data[r][rd];
                count(line, cols.len(), rd)?;
                for (c, sub) in &cols {
                    count(&line[c], sub.len(), c)?;
                    for d in sub {
                        number(&line[c][d], &format!("{r}/{rd}/{c}/{d}"))?
                    }
                }
            }
        }
    } else {
        if cross.iter().any(|k| m.get(k).is_some())
            || m.get("nodes").is_some() == m.get("items").is_some()
        {
            return Err("items와 nodes 중 하나만 사용하세요.".into());
        }
        let a = list(&m["attributes"], "attributes")?;
        for t in a {
            text(t, "attributes", true)?
        }
        let items = m.get("items").is_some();
        let k = if items { "items" } else { "nodes" };
        let depth = walk(&m[k], k, 1, a.len(), items)?;
        if !m["level_labels"].is_null() {
            let labels = list(&m["level_labels"], "level_labels")?;
            if depth != labels.len() {
                return Err("분류 열 수와 실제 깊이가 다릅니다.".into());
            }
            for l in labels {
                text(l, "level_labels", false)?
            }
        }
    }
    Ok(())
}
pub fn warn(nodes: &[Node], attrs: &[Value], path: &str) {
    for n in nodes {
        if n.children.is_empty() {
            continue;
        }
        let name = format!("{path}/{}", n.label);
        if let Some(s) = &n.summary {
            for (j, x) in s.iter().enumerate() {
                if !x.is_number() {
                    continue;
                }
                let values: Option<Vec<_>> = n
                    .children
                    .iter()
                    .map(|ch| {
                        ch.summary
                            .as_ref()
                            .or(ch.values.as_ref())?
                            .get(j)
                            .filter(|v| v.is_number())
                            .map(decimal)
                    })
                    .collect();
                if let Some(v) = values {
                    let sum: BigDecimal = v.into_iter().sum();
                    if sum != decimal(x) {
                        eprintln!("CHECK {name} {} 입력 {x}, 세부 합 {sum}", attrs[j])
                    }
                }
            }
        }
        warn(&n.children, attrs, &name)
    }
}
