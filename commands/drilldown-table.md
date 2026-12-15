---
description: 드릴다운(corner-header / ┌) 계층형 표를 Excel/Word/PPT로 생성 (방향·테마·스타일 옵션).
argument-hint: <데이터 설명 또는 데이터 파일 경로> [orient: row|column|both] [theme: color|grey|mono] [style: corner|band] [format: xlsx|docx|pptx]
---

드릴다운(corner-header / ┌, 일명 ㄱ자) 표를 만든다: $ARGUMENTS

`drilldown-table` 스킬을 그대로 따른다. 스킬 루트 `$SKILL` = `${CLAUDE_PLUGIN_ROOT}`(플러그인) 또는 레포 디렉터리.
생성 파일은 현재 작업 디렉터리에 쓴다.

1. 요청에서 **orient**(row/column/both)·**theme**(color/grey/mono)·**style**(corner/band)·**format**(xlsx/docx/pptx)을 파싱한다.
   불명확하면 기본값(row·color·corner·xlsx)으로 진행하되 한 줄로 알린다. 데이터가 모호하면 먼저 질문한다.
   사용자가 "실셀/밴드형" 또는 단계별 어두운→밝은 세로 밴드 참조 양식을 보여주면 **style=band(row 전용, 테마 color/grey 전용)**.
2. 데이터를 `$SKILL/examples/`의 스키마에 맞춰 `data.yaml`로 작성한다
   (2단계 row/column → `sample_column.yaml`, both → `sample_both.yaml`,
   **3단계 이상 → `sample_nodes_band.yaml`의 `nodes` 재귀 트리 + `level_labels`** — 들여쓰기 문자로 흉내내지 말 것).
   퍼센트는 `"21%"` 문자열, 계/총계는 both에서 자동 합산.
3. Windows x64에서는 `$SKILL/bin/windows-x64/drilldown-table.exe`를 사용한다. `--preview data.yaml <orient> <theme> <style>`로 확인한 뒤 `data.yaml OUT.<ext> <orient> <theme> <style> --new`로 저장한다.
4. CHECK가 나오면 합산할 수 있는 지표인지 원본과 대조한다. 다른 플랫폼에서는 SKILL.md의 Python 절차를 따른다.
5. 결과 파일을 다시 열어 원본과 수치, 레이아웃을 대조하고 경로와 사용한 옵션을 보고한다.
