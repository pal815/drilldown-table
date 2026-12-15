# drilldown-table — 드릴다운(┌ / 코너헤더) 계층형 표 생성기

상위 항목을 좌상단 코너에 두고 세부(drill-through)를 옆 열·아래 행으로 **┌ 모양**으로 펼쳐 묶는,
기업 보고서·실적 자료식 **계층형 표(일명 "ㄱ자 표")** 를 **Excel(.xlsx)·Word(.docx)·PowerPoint(.pptx)** 로 생성합니다.

**데이터만 주면** 동일 양식으로 3종 문서를 만들고, **방향 3 × 테마 3 × 스타일 2**를 옵션으로 받습니다.

- **방향** — `row`(항목 세로) · `column`(항목 가로) · `both`(행·열 2D 교차표)
- **테마** — `color`(네이비/연파랑) · `grey`(그레이스케일) · `mono`(테두리만)
- **스타일** — `corner`(기본, v14 ㄱ자 브래킷) · `band`(실셀 밴드형: 단계별 어두운→밝은 세로 밴드, 병합·아웃라인 없음 — row·color/grey 전용)
- **다단계** — 대분류>중분류>… 최대 8단계, 가지마다 깊이를 다르게 지정 가능
- 단일 IR(공용 중간표현) → 3 렌더러. corner 양식은 v14로 동결.

## 오프라인에서 시작하기

Windows 배포본은 압축을 풀고 **드릴다운표생성기.exe**를 실행하세요. 일반 파일은 인터넷, Office, Python 설치 없이 처리합니다. [입력 방법과 제한 사항](app/사용법.txt)을 참고하세요.

- Excel 양식이나 복사한 표, YAML, JSON 파일을 읽습니다. 저장 전에 표의 일부와 입력 합계 차이를 확인할 수 있습니다.
- 교차표는 빈칸, 중복된 행과 열, 숫자가 아닌 값을 검사합니다. 수식은 계산 결과를 값으로 붙여넣으세요.
- 저장소에 포함된 [Rust 실행 파일](bin/windows-x64/drilldown-table.exe)은 Windows x64에서 설치 없이 실행됩니다. 일반 XLSX 입력은 [입력양식](examples/입력양식.xlsx)에 맞춰 작성하세요.

~~~powershell
$bin = '.\bin\windows-x64\drilldown-table.exe'
& $bin --check examples/sample_both.yaml both
& $bin --preview examples/sample_nodes_band.yaml row grey band
& $bin examples/sample_column.yaml report.xlsx row color --new
& $bin examples/입력양식.xlsx report.docx both grey --new
& $bin examples/sample_nodes_band.yaml report.pptx row grey band --new
~~~

`--new`를 생략하면 지정한 출력 파일을 교체합니다. TSV 파일은 UTF-8로 저장하세요. 분류 열을 직접 지정하려면 `--depth 3`처럼 입력합니다. [Rust 사용법](rust/SPEC.md)과 [Office 검사 결과](rust/TEST_REPORT.md)를 참고하세요.

### Python 개발 환경

```powershell
python -m pip install openpyxl python-docx python-pptx PyYAML customtkinter Pillow
python drilldown_table.py --check examples/sample_nodes_band.yaml row grey band
python app/app.py
python -m unittest discover -s tests -v
```

Windows 실행 파일을 빌드할 때는 PyInstaller와 pywin32도 필요합니다.

## 결과 예시

**다단계(depth 2~4)** — 상위 ▸ 중간 ▸ 세부를 ┌ 모양으로 묶는 행 기준 표(가지별 깊이 달라도 됨):

![다단계 결과 예시](docs/images/multilevel_color.png)

**열 기준(`column`)** — 항목이 가로로 펼쳐지고 세부가 아래로:

![열 기준 결과](docs/images/column_color.png)

**행+열 2D 교차표(`both`)** — 좌상단 코너에 `행 ＼ 열`, 양방향 드릴다운:

![행+열 2D 결과](docs/images/both_color.png)

**테마 3가지** — `color` · `grey` · `mono`:

<table><tr>
<td><img src="docs/images/row_color.png" width="280" alt="color 테마"></td>
<td><img src="docs/images/row_grey.png" width="280" alt="grey 테마"></td>
<td><img src="docs/images/row_mono.png" width="280" alt="mono 테마"></td>
</tr><tr>
<td align="center"><b>color</b></td><td align="center"><b>grey</b></td><td align="center"><b>mono</b></td>
</tr></table>

> 위 스크린샷은 [`docs/make_screenshots.py`](docs/make_screenshots.py)로 재생성합니다(Windows + Excel 필요). 원본 산출물은 [`samples/`](samples/) 참고.

---

## 네 가지 사용 방법

Rust와 Python은 같은 입력 구조와 표 양식을 사용합니다.

### 1) Claude Code / Codex 스킬 (플러그인)
리포 루트가 그대로 Claude Code 스킬·플러그인입니다([`SKILL.md`](SKILL.md), [`.claude-plugin/plugin.json`](.claude-plugin/plugin.json), [`commands/`](commands/)).
- 개인 스킬: 리포를 `~/.claude/skills/drilldown-table`로 두거나 플러그인으로 설치.
- "사업부별 실적 표 만들어 / 드릴다운 표 / ㄱ자 표" 같은 요청에 발동.
- 데이터 스키마는 [`examples/`](examples/)의 `sample_column.yaml`(row·column) / `sample_both.yaml`(both) 참고.

### 2) 데스크톱 앱 (EXE) — 언어모델·파이썬 불필요
일반 사무직용 GUI. 엑셀 첨부 또는 **클립보드 붙여넣기** → 방향·테마·포맷 선택 → 생성.
보호 파일은 권한이 있는 경우 **Excel로 열기**를 선택합니다. 빌드·배포는 [`app/`](app/) 참조.
```powershell
cd app
.\build.ps1          # PyInstaller onedir EXE (창모드). -OneFile / -Console 옵션
```

### 3) 웹 (브라우저, 설치 0) — 잠긴 PC용
기본 웹 버전은 실행 시 CDN에서 Pyodide를 불러옵니다. 인터넷이 없는 환경에서는 Windows 앱을 사용하세요.
```powershell
cd app
py build_web.py      # → app/drilldown_web.html 생성(엔진 바뀌면 다시 실행)
```

### 4) Python에서 직접
```python
import drilldown_table as G
G.generate(model, "out.xlsx", "row", "color")          # 단일 (v14 ㄱ자)
G.generate(model, "out.xlsx", "row", "grey", "band")   # 실셀 밴드 스타일(row 전용)
# 또는 CLI:  py drilldown_table.py data.yaml out.pptx column grey
#           py drilldown_table.py data.yaml out.xlsx row grey band
```
다단계(3~8) 계층은 `nodes` 재귀 트리 + `level_labels`로 입력한다(`examples/sample_nodes_band.yaml`).

---

## 리포 구조

```
drilldown-table/
├─ drilldown_table.py        # Python 엔진 — IR + 3 렌더러 + 레이아웃 빌더
├─ rust/ 및 bin/            # Rust 소스와 Windows x64 실행 파일
├─ SKILL.md                  # Claude/Codex 스킬 정의
├─ .claude-plugin/           # 플러그인 매니페스트
├─ commands/                 # /drilldown-table 슬래시 커맨드
├─ examples/                 # 입력 데이터 스키마 예시(YAML)
├─ samples/                  # 쇼케이스 출력물(v14 × 3테마 × 3포맷)
├─ render_png.py / render_pptx_png.py / render_docx_png.py   # 검수용 PNG 렌더
└─ app/                      # 독립 배포 wrapper(EXE + 웹)
   ├─ app.py · excel_io.py   # GUI/CLI + 입력양식↔모델 어댑터
   ├─ build.ps1 · build_web.py · sign.ps1
   ├─ assets/                # GUI 아이콘·미리보기 썸네일
   ├─ RELEASE.md · 사용법.txt · 웹버전_안내.txt
   └─ make_*.py · pyodide_verify.mjs
```

Windows 스킬은 Rust 실행 파일을 우선 사용합니다. 데스크톱 앱은 Python 엔진을 내장합니다.
별도 위치(`~/.claude/skills/…`, `~/.codex/skills/…`)에 설치된 사본은 [`sync.ps1`](sync.ps1)로 동기화합니다:
```powershell
.\sync.ps1            # Claude + Codex 둘 다 (엔진·예시·렌더, Claude는 SKILL/plugin 포함)
```

## 요구 사항
- Python 3.10+ (Python 개발 시). 끝사용자는 EXE/웹이면 **불필요**.
- 패키지: `openpyxl`, `python-docx`, `python-pptx`, `PyYAML`(스킬 입력), `customtkinter`·`Pillow`(앱 GUI), `pywin32`(Excel COM·검수 렌더).
- Excel COM 입력/PNG 검수 렌더는 Windows + Microsoft Excel 필요.

## 라이선스
[MIT](LICENSE)
