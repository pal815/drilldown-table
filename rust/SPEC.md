# Rust CLI 0.2.0

Windows x64 실행 파일은 Python, Office, 네트워크 연결 없이 표를 생성합니다. 실행 파일에 포함된 blank.pptx는 python-pptx의 빈 프레젠테이션에서 슬라이드 크기를 13.333 × 7.5인치로 지정한 파일입니다. 실행 시 Rust가 표와 슬라이드를 작성합니다.

## 명령

~~~text
drilldown-table --check DATA [row|column|both] [color|grey|mono] [corner|band]
drilldown-table --preview DATA [방향] [테마] [스타일]
drilldown-table DATA OUTPUT [방향] [테마] [스타일] [--new] [--depth N]
~~~

- DATA는 YAML, JSON, 입력양식에 맞춘 XLSX, UTF-8 TSV입니다. 표준 입력은 파일명 대신 `-`를 쓰고 TSV를 전달하세요.
- OUTPUT 확장자는 xlsx, docx, pptx입니다. 기본값은 row, color, corner입니다. band는 row와 color 또는 grey에서 사용합니다.
- `--check`는 구조와 값, 합계를 확인합니다. `--preview`는 처음 100행과 30열의 값까지 표시합니다. 자동화에서 종료 코드가 0인지 확인하세요. CHECK는 검토가 필요한 합계 차이입니다. 정상 종료하더라도 표시할 수 있습니다.
- XLSX와 TSV는 분류 열 수를 자동으로 추정합니다. 코드가 숫자이거나 속성에 텍스트가 섞이면 `--depth 2`부터 `--depth 8`까지 직접 지정하세요. 양식과 합산 규칙은 [앱 사용법](../app/사용법.txt)을 참고하세요.
- `--new`는 같은 파일명이 있을 때 번호를 붙입니다. 생략하면 지정한 경로를 교체합니다. 임시 파일에 저장해 ZIP 검사를 마친 뒤 결과를 반영합니다.
- `--dump-ir`로 표 구조를 JSON으로 확인할 수 있습니다. 기존 호출 방식인 `DATA unused.xlsx row color --dump-ir`도 지원합니다.

## 입력과 출력 제한

표 안의 식별자는 문자열로 입력하세요. 교차표는 모든 교차점에 숫자가 필요하고, 같은 그룹의 세부 항목은 중복될 수 없습니다. 요약값과 세부 합이 달라도 원래 요약값을 유지합니다. 예를 들어 sample_nodes_band.yaml의 B사업부 1차와 2차는 각각 598과 627로 기재되어 있지만 제공된 하위 항목 합은 405와 393입니다. 예시의 차이를 임의로 보정하지 않습니다.

분류는 최대 8단계입니다. Word는 최대 63열이며 표 폭에 따라 용지 방향과 크기를 조정합니다. PowerPoint는 22열, 머리글 포함 장당 최대 20행입니다. 긴 텍스트와 매우 넓은 표는 최종 문서에서 줄바꿈을 확인하세요. 보호 문서는 일반 파일로 직접 읽지 않습니다. 권한이 있는 경우 Windows 앱에서 Excel로 열기를 사용하세요.

## 빌드와 검사

rust 폴더에서 `cargo build --locked --release`로 빌드합니다. 의존성이 캐시에 있으면 `--offline`을 추가할 수 있습니다. 배포용 Windows 실행 파일은 bin/windows-x64에 둡니다. [검사 방법](TEST_REPORT.md)을 참고하세요.

---

<details>
<summary>초기 포팅 사양 (0.1, 과거 기록)</summary>

# drilldown-table — Rust port SPEC (implementation contract)

## Goal
Reimplement the drilldown-table engine in **Rust** as a single static CLI binary so the Claude/Codex
**skill** can generate tables **without Python**. Scope is **xlsx + docx ONLY** (NOT pptx).

## Source of truth
`../drilldown_table.py` — the Python engine. **READ IT FULLY and port it faithfully.** Output must match
the IR fixtures (below). Do NOT read/port `../app/excel_io.py` (Excel COM, clipboard, depth-autodetect,
autosum) — that is app-only and OUT OF SCOPE. The skill invokes
`py drilldown_table.py data.yaml out.ext orient theme`; you reproduce exactly that path.

## CLI
```
drilldown-table <data.{yaml,json}> <out.{xlsx,docx}> [row|column|both] [color|grey|mono]
```
- Defaults: `orient=row`, `theme=color` (match Python `__main__`).
- Output extension picks the renderer. `.pptx` → exit non-zero with:
  `pptx is not supported in the Rust build; use the Python engine.`
- Hidden debug flag **`--dump-ir`**: instead of rendering, print the post-`layout`+`themed` Grid as JSON
  (schema below) to stdout. Used by the test harness.

## What to port (functions in drilldown_table.py)
- **Input**: `load_data` (YAML/JSON) → model dict. Use `serde` + `serde_yaml` + `serde_json`.
- **IR**: `GCell` (fields: `value,text,numfmt,fill,bold,size,halign,indent,wrap,color,top,left,right,bottom`),
  `Grid` (`g`: map (r,c)→GCell, plus `merges, soft_merges, widths, heights, outline_rows, outline_cols, freeze, nr, nc, _depth`).
- **Formatting**: `_disp`/`_fmt` (int/float → `#,##0` via `{:,}`; percent string `"21%"`→`0.21` with fmt
  `0%`/`0.0%`; else text), `_looks_num`. (These are already baked into the IR fixtures.)
- **Color/theme**: `_interp` (hex interpolation, `round`, `%02X`), `_level_fill`, `themed`. Copy the exact
  palette constants (HEAD_FILL, SUB_FILL, C_NAVY, C_TEXT, C_MUTE, C_GRID, C_HEAVY, FONT="맑은 고딕",
  THIN="thin", HEAVY="medium", …) from the engine verbatim.
- **Layout**: `layout` + `_build_row`, `_build_column` (`_build_column_ndepth` / `_build_column_2level`),
  `_build_both`, and helpers `_normalize_items, _nodes_of, _max_depth, _tree_size, _vband, _hband,
  _titles, _merge, _style, _lbl, _edges, _box, _clear_left, _outer, _Al, _grid_borders`.
- **Border reconcile (render-time)**: `reconcile, _region_border, _heaviest, _merge_maps, _is_dark`.
- **Render**: `render_xlsx` → **rust_xlsxwriter**; `render_docx` → **docx-rs**.

## IR JSON schema (`--dump-ir` output AND the oracle in `fixtures/ir/`)
```
{ "nr": int, "nc": int, "depth": int|null,
  "freeze": [r,c]|null,
  "merges": [[r1,c1,r2,c2], ...], "soft_merges": [...],
  "widths": {"<col>": number}, "heights": {"<row>": number},
  "outline_rows": {"<row>": level}, "outline_cols": {...},
  "cells": { "r,c": { "value":num|str|bool|null, "text":str, "numfmt":str|null,
                       "fill":hex6|null, "bold":bool, "size":int, "halign":str|null,
                       "indent":int, "wrap":bool, "color":hex6, "top":"thin"|"medium"|null,
                       "left":..., "right":..., "bottom":... } } }
```
- `--dump-ir` dumps the grid **after `layout`+`themed` but BEFORE `reconcile`** (the fixtures are
  pre-reconcile). `reconcile` runs only inside the renderers.
- `fill`/`color` are 6-hex uppercase strings without `#`, or null. Borders are `"thin"|"medium"|null`.

## Crates
`rust_xlsxwriter`, `docx-rs`, `serde`, `serde_yaml`, `serde_json`. Pure-Rust only (musl-static friendly).

## Rendering specifics
- **xlsx**: per-side borders `thin`/`medium` (colors = C_GRID / C_HEAVY); solid fills (ARGB from `fill`);
  number formats; font `맑은 고딕`; bold; halign + indent + wrap; merge ranges from `grid.merges`;
  freeze panes from `grid.freeze`; column widths from `grid.widths`; hide gridlines.
- **docx**: table with per-cell borders, cell shading (fill), `grid_span`/`v_merge` for merges,
  `RunFonts::east_asia("Malgun Gothic")`, sizes, bold, alignment + indent, fixed layout + column widths.
  (`w:noWrap` is unsupported by docx-rs — OK to skip; note it in TEST_REPORT.md.)

## DONE criteria (verify, don't claim)
1. `cargo build --release` → `target/release/drilldown-table[.exe]`.
2. **All 15 IR fixtures MATCH**: for each `fixtures/ir/<name>_<orient>_<theme>.json`, run
   `target/release/drilldown-table fixtures/inputs/<name>.yaml out.xlsx <orient> <theme> --dump-ir > dump.json`
   then `py fixtures/compare_ir.py dump.json fixtures/ir/<tag>.json` → must print `MATCH`.
   (This proves layout + theming + formatting parity. The names: twolevel{row,column}, both{both},
   multilevel{row,column}, × {color,grey,mono}.)
3. Rendering every tag to `.xlsx` and `.docx` succeeds with no error.
4. Write `TEST_REPORT.md`: pass/fail per fixture + any intentional deviations.

## Constraints
- Release profile: `opt-level="z"`, `lto=true`, `codegen-units=1`, `panic="abort"`, `strip=true`.
- One crate, binary name `drilldown-table`. No pptx / COM / clipboard / excel_io.
- Work autonomously; do not ask questions. Prefer matching the IR exactly over "close enough".

</details>
