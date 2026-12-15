use super::*;
pub fn apply(g: &mut Grid, grey: bool) {
    let depth = g.depth.unwrap();
    let first = g.freeze.unwrap().0;
    let header = first - 1;
    let fills = if grey {
        ["595959", "D9D9D9", "F2F2F2"]
    } else {
        ["2F5597", HEAD_FILL, SUB_FILL]
    };
    let fill = |level: usize| {
        if level + 1 >= depth {
            None
        } else {
            fills.get(level).copied()
        }
    };
    g.word_merges.clear();
    g.outline_rows.clear();
    g.summary_below = None;
    g.freeze = Some((first, 1));
    g.heights.insert(header, 30.);
    for c in 1..=g.nc {
        let width = if c > depth {
            9.
        } else if c == depth && depth >= 2 {
            22.
        } else if depth >= 3 && c == depth - 1 {
            24.
        } else if c == 1 {
            11.
        } else if c == 2 {
            14.
        } else {
            12.
        };
        g.widths.insert(c, width);
        let cell = g.cell(header, c);
        let text = cell.text.clone();
        *cell = GCell::default();
        if !text.is_empty() {
            cell.value = Some(json!(text));
            cell.text = text
        }
        style(
            cell,
            true,
            10,
            C_WHITE,
            Some(if grey { "404040" } else { C_NAVY }),
            Some(A_LEFT),
        );
    }
    let levels: Vec<_> = (first..=g.nr)
        .map(|r| {
            (1..=depth)
                .find(|c| g.g.get(&(r, *c)).is_some_and(|x| !x.text.is_empty()))
                .unwrap()
                - 1
        })
        .collect();
    for (i, &level) in levels.iter().enumerate() {
        let next = levels.get(i + 1).copied().unwrap_or(0);
        for c in 1..=g.nc {
            let cell = g.cell(first + i, c);
            let mut old = std::mem::take(cell);
            cell.value = old.value.take();
            cell.text = old.text;
            let color = if level == 0 && depth > 1 {
                C_WHITE
            } else if level == depth - 1 && depth > 1 {
                "A6A6A6"
            } else {
                C_TEXT
            };
            if c <= depth {
                let f = fill((c - 1).min(level));
                style(
                    cell,
                    c == level + 1 && f.is_some(),
                    if level == 0 && c == 1 { 11 } else { 10 },
                    if c == level + 1 { color } else { C_TEXT },
                    f,
                    if c == level + 1 { Some(A_LEFT) } else { None },
                );
                if c == depth && level == depth - 1 {
                    cell.left = Some(THIN.into())
                }
                if c > 1
                    && c > next
                    && (c <= level + 1 || (i + 1 < levels.len() && c > next + 1 && f.is_none()))
                {
                    cell.bottom = Some(THIN.into())
                }
            } else {
                cell.numfmt = old.numfmt;
                cell.halign = old.halign;
                style(
                    cell,
                    fill(level).is_some() && level < 2,
                    10,
                    color,
                    fill(level),
                    None,
                );
                cell.bottom = Some(THIN.into());
                if level > 0 {
                    cell.top = Some(THIN.into())
                }
            }
            cell.top_align = true;
        }
    }
}
