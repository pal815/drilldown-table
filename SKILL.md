---
name: drilldown-table
description: >
  드릴다운(corner-header / ┌, 일명 ㄱ자) 계층형 표를 Excel(.xlsx)·Word(.docx)·PowerPoint(.pptx)로 생성한다.
  상위 항목을 좌상단 코너에 두고 세부(drill-through)를 옆 열·아래 행으로 ┌ 모양으로 펼치는
  기업 보고서·실적 자료식 표. 트리거 — "ㄱ자 표/포맷", "기역자 표", "corner header table",
  "drill-down 표 만들어", "사업부별 실적 표", "이 데이터로 계층형/드릴다운 표 엑셀/워드/ppt로",
  "3단계/4단계/5단계 계층 표", "밴드형/실셀 드릴다운".
  방향(행/열/행+열)·테마(컬러/그레이/테두리만)·스타일(corner ㄱ자/band 밴드)·포맷 3종을 옵션으로 받는다.
---

# drilldown-table — 드릴다운(┌) 표 생성기

상위 항목 + 세부(drill-through)를 ┌ 모양으로 묶는 계층형 표(일명 "ㄱ자 표")를 **데이터만 주면** Office 3종으로 생성한다.
양식은 사용자 확정(v14): 항목 띠 + 세부 들여쓰기, 계(합계) 통합, 헤더 위계, 안쪽 ┌ 분리선.

## 0. 실행 환경

이 파일이 있는 폴더가 스킬 루트다. Windows x64는 동봉한 `bin/windows-x64/drilldown-table.exe`로 세 형식을 모두 생성한다. 인터넷, Python, Office 설치가 필요 없다. 다른 환경은 Python 엔진을 사용할 수 있다. Python에는 openpyxl, python-docx, python-pptx, PyYAML이 필요하다.

## 1. 옵션 결정 (사용자 요청에서 파싱; 모르면 묻기)
- **orient**: `row`(항목 세로·세부 ↓) · `column`(항목 가로·세부 →) · `both`(행·열 모두 드릴다운, 2D 교차표)
- **theme**: `color`(네이비/연파랑) · `grey`(그레이스케일) · `mono`(테두리만, 채움 없음)
- **style**: `corner`(기본, v14 ㄱ자 — HEAVY 브래킷·아웃라인 ±) · `band`(실셀 밴드형, **row 전용·테마 color/grey 전용**(mono 비호환 — 채움이 곧 구조))
  - **band를 선택하는 신호**: 사용자가 "실셀/밴드형/보고서 원본 양식", 단계마다 어두운→밝은 세로 밴드가
    블록을 관통하는 참조 파일(예: "인용출처 정리" 류)을 보여줄 때, 또는 4~5단계 깊은 계층을 한 시트에 펼칠 때.
    band = 병합 0·아웃라인 0·가로 thin 룰만·상단 정렬·행 고정 freeze·최하위 잎은 흰 배경+회색 텍스트.
- **format**: 출력 확장자 `.xlsx` / `.docx` / `.pptx`

## 2. 데이터 작성 (YAML 권장)
**2단계 row · column** (`$SKILL/examples/sample_column.yaml` 참고):
```yaml
title: ...           # 선택
unit: ...            # 선택
corner_label: 사업부   # 선택
attributes: [매출, 영업이익, 점유율]
items:
  - label: A사업부
    summary: [1200, 180, "21%"]    # 선택(합계 줄). 퍼센트는 "21%" 문자열.
    details:
      - { label: Q1, values: [280, 38, "20%"] }
```
**3단계 이상(3~8) → 반드시 `nodes` 재귀 트리** (`$SKILL/examples/sample_nodes_band.yaml` 참고).
⚠️ 다단계를 `items`에 라벨 들여쓰기 문자("▸", "　")로 흉내내지 말 것 — 세부가 한 열에 뭉개진다.
```yaml
level_labels: [사업부, 브랜드, 구분, 채널, 속성]   # 단계명(헤더 열 이름) — 다단계 필수 권장
attributes: [1차, "%", 2차, "%"]
nodes:
  - label: A사업부
    summary: [755, null, 839, null]   # 그룹 행에 표시할 값(없으면 null/생략)
    children:
      - label: 자사
        summary: [335, "44.4%", 390, "46.5%"]
        children:
          - label: 공식몰
            values: [254, "33.6%", 269, "32.1%"]   # 잎(leaf)은 values
          - ...
```
**both** (`$SKILL/examples/sample_both.yaml` 참고) — 계/총계는 자동 합산:
```yaml
title: ...
corner_label: "사업부 ＼ 연도"
row_groups: [ { label: A사업부, details: [국내, 해외] }, ... ]
col_groups: [ { label: "2023", details: [상반기, 하반기] }, ... ]
data: { A사업부: { 국내: { "2023": { 상반기: 700, 하반기: 750 }, ... } } }
```
숫자는 그대로(천단위 자동), 퍼센트는 `"21%"` 문자열(엔진이 실수+서식으로 변환).

## 3. 검증과 생성

Windows에서는 아래 예시의 경로와 옵션을 실제 입력에 맞춘다. 먼저 검사하고, 오류가 있으면 원본을 대조해 수정한다. 검사를 피하려고 엔진을 바꾸지 않는다.

~~~powershell
$bin = Join-Path $SKILL 'bin/windows-x64/drilldown-table.exe'
& $bin --preview data.yaml row grey corner
if ($LASTEXITCODE -eq 0) { & $bin data.yaml out.xlsx row grey corner --new }
~~~

- `--check`는 검사만 한다. `--preview`는 처음 100행과 30열까지 표시한다. `--new`는 파일 이름이 겹치면 번호를 붙인다.
- 양식에 맞는 XLSX, UTF-8 TSV, YAML, JSON을 지원한다. 숫자 코드나 문자 값이 있으면 XLSX와 TSV에 `--depth 3`처럼 분류 열 수를 지정한다. 수식은 계산된 값으로 입력한다.
- Python으로 YAML이나 JSON을 처리할 때는 `python drilldown_table.py --check data.yaml row grey corner`로 확인한 뒤 `python drilldown_table.py data.yaml out.xlsx row grey corner`로 생성한다.
- 방향, 테마, 스타일을 실제 요청에 맞춘다. 출력은 xlsx, docx, pptx 중에서 고른다. 기존 파일을 보존하려면 새 경로를 사용한다.
- 각 값 목록의 길이는 속성 수와 같아야 한다. 빈칸은 null로 표시한다. 교차표에는 숫자가 모두 필요하다. 빠진 값을 임의로 0으로 채우지 않는다.
- CHECK가 나오면 원본과 대조한다. 평균, 비율, 단가처럼 합산할 수 없는 지표는 입력값을 유지한다. 요약값을 임의로 보정하지 않는다.
- 여러 시트는 G.build_workbook([(model, "row"), (model, "column")], path, theme, style)을 쓴다.
- 생성 후 결과 파일을 다시 열어 대표 값과 합계, 표 크기를 대조한다. PowerPoint는 다음 장으로 넘어가는 구간도 확인한다.

## 4. 검수 (선택, 권장)
- Excel: `py "$SKILL/render_png.py" out.xlsx` → PNG. PPT: `render_pptx_png.py`. Word: `render_docx_png.py`(Word COM→PDF→PNG).
- 렌더 PNG를 직접 보고 ┌ 구조·테두리·색을 확인한 뒤 사용자에게 경로와 함께 보고.

## 5. 양식 규칙 (변경 금지)
**corner (v14 확정)**
- ┌ = 항목 띠(세로) + 헤드라인(가로), medium 테두리. 세부는 안쪽 ┌로 한 번 더 분리.
- 계(합계)는 항목과 통합(별도 '계' 라벨 없음). both 모드: 연도 헤더 행 전체가 헤더색(계 서브라벨과 동색).
- mono(테두리만)은 채움 전부 투명, 검정 medium / 회색 thin 테두리.

**band (실셀 밴드형 — 참조 양식 고정, row 전용)**
- 헤더 1줄 = 단계명+속성명, 어두운 띠(grey: 404040·백색 볼드), 높이 30, 그 아래 행 고정(freeze, 열 고정 없음).
- 단계별 라벨 열 1개씩. 각 단계의 채움이 블록 전체를 세로로 관통(**병합·아웃라인 없음**):
  레벨0=어두운 밴드(grey: 595959·백색 11pt 볼드) → 레벨1=head(D9D9D9) → 레벨2=sub(F2F2F2) → 레벨3+·최하위=흰색.
- 라벨 볼드 = 채움 있는 단계만, 값 볼드 = 레벨 0·1만. 최하위 잎 = 텍스트·값 모두 회색(A6A6A6).
- 테두리 = 값 영역 가로 thin 룰만(세로선·HEAVY 없음) + 최하위 잎 라벨 좌측 thin + 블록 끝 라벨 열 구분선.
- 전체 상단 정렬(top).

양식을 바꿀 때는 Python과 Rust 양쪽의 출력 및 기준 표를 함께 검증한다.
