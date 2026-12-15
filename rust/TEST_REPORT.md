# Windows Office 검증 결과

2026년 12월 15일 Windows x64, Microsoft Excel 16.0, Word 16.0, PowerPoint 16.0에서 확인했습니다. 최종 결과는 같은 사례를 여러 번 실행했을 때 마지막 결과만 집계했습니다.

| 엔진 | Excel | Word | PowerPoint |
|---|---:|---:|---:|
| Rust 0.2.0 | 23/23 | 24/24 | 23/23 |
| Python | 23/23 | 24/24 | 23/23 |

두 엔진에서 총 140개 문서를 각 Office 프로그램으로 열었습니다. 기본 15가지 조합에 5단계 밴드형 두 테마, 합계 생략, 특수문자와 소수 및 퍼센트, 세부 항목 200개, 8단계 계층, 20열, 긴 한글 이름을 추가했습니다. Word는 세부 행 없이 합계만 있는 항목까지 추가로 검증했습니다.

- Excel에서 원본과 셀 값, 의도하지 않은 수식, 숫자 표시 오류, 틀 고정과 대표 그룹 수준을 확인했습니다.
- Word에서 표의 행 수, 원본 텍스트 포함 여부, 여러 쪽의 반복 머리글을 검사하고 PDF로 내보냈습니다. 넓은 표에서 숫자와 퍼센트가 줄바꿈되던 문제를 고친 뒤 대표 사례를 육안으로 대조했습니다.
- PowerPoint에서 표 크기와 슬라이드 범위, 셀 텍스트와 글자 영역을 검사했습니다. 긴 표는 장별 대표 행을 검사하고 별도 자동 테스트에서 200개 세부 항목의 순서와 누락 여부를 대조했습니다. 200개 항목은 12장으로 나뉘었습니다.
- 회귀 테스트 19개를 통과했습니다. 기존 기준 데이터 15종, 엔진별 500개 교차표 계산, 중복 키, 누락값, 수식, 정밀도, 파일 보존 등을 검사했습니다.

대표 출력은 별도로 눈으로 확인했습니다. 모든 셀의 시각적 품질, 다른 Office 버전, 보호 문서와 다른 글꼴 환경은 보장하지 않습니다.

## Word 병합 추가 검증

행 기준 그룹은 세로로 병합하고, 열 기준 그룹과 교차표 연도는 가로로 병합했습니다. 안쪽 ㄱ자 선은 세부 셀의 윗변과 왼쪽 변에 그립니다. 밴드형의 데이터 영역은 병합하지 않습니다.

Word에서 4단계 예시를 다른 이름으로 저장하고 병합 범위를 대조했습니다. 제목과 단위를 제외한 본문의 가로 병합 9곳, 세로 병합 8곳이 유지됐습니다. 세로 병합이 있는 Word 표에서 행을 번호로 선택하는 일부 매크로는 제약이 있습니다. 검사 도구는 반복 머리글을 문서 XML에서 확인합니다.

## 재현 방법

저장소 루트에서 실행합니다. Office 자동 검사는 Windows에 Office와 pywin32가 필요합니다. 새 작업 폴더를 사용하세요.

~~~powershell
python -X utf8 -m unittest discover -s tests -v
python -X utf8 tests/office_windows.py ./office-results --formats docx
~~~

## 사례별 결과

~~~text
PASS py_both_both_color_corner.docx 1 pages
PASS py_both_both_color_corner.pptx 1 slides
PASS py_both_both_color_corner.xlsx 10x8
PASS py_both_both_grey_corner.docx 1 pages
PASS py_both_both_grey_corner.pptx 1 slides
PASS py_both_both_grey_corner.xlsx 10x8
PASS py_both_both_mono_corner.docx 1 pages
PASS py_both_both_mono_corner.pptx 1 slides
PASS py_both_both_mono_corner.xlsx 10x8
PASS py_deep_row_color_corner.docx 1 pages
PASS py_deep_row_color_corner.pptx 1 slides
PASS py_deep_row_color_corner.xlsx 9x9
PASS py_five_row_color_band.docx 1 pages
PASS py_five_row_color_band.pptx 2 slides
PASS py_five_row_color_band.xlsx 22x9
PASS py_five_row_grey_band.docx 1 pages
PASS py_five_row_grey_band.pptx 2 slides
PASS py_five_row_grey_band.xlsx 22x9
PASS py_labels_row_grey_corner.docx 1 pages
PASS py_labels_row_grey_corner.pptx 1 slides
PASS py_labels_row_grey_corner.xlsx 3x3
PASS py_long_row_grey_corner.docx 7 pages
PASS py_long_row_grey_corner.pptx 12 slides
PASS py_long_row_grey_corner.xlsx 203x3
PASS py_multilevel_column_color_corner.docx 1 pages
PASS py_multilevel_column_color_corner.pptx 1 slides
PASS py_multilevel_column_color_corner.xlsx 7x9
PASS py_multilevel_column_grey_corner.docx 1 pages
PASS py_multilevel_column_grey_corner.pptx 1 slides
PASS py_multilevel_column_grey_corner.xlsx 7x9
PASS py_multilevel_column_mono_corner.docx 1 pages
PASS py_multilevel_column_mono_corner.pptx 1 slides
PASS py_multilevel_column_mono_corner.xlsx 7x9
PASS py_multilevel_row_color_corner.docx 1 pages
PASS py_multilevel_row_color_corner.pptx 1 slides
PASS py_multilevel_row_color_corner.xlsx 11x5
PASS py_multilevel_row_grey_corner.docx 1 pages
PASS py_multilevel_row_grey_corner.pptx 1 slides
PASS py_multilevel_row_grey_corner.xlsx 11x5
PASS py_multilevel_row_mono_corner.docx 1 pages
PASS py_multilevel_row_mono_corner.pptx 1 slides
PASS py_multilevel_row_mono_corner.xlsx 11x5
PASS py_optional_column_grey_corner.docx 1 pages
PASS py_optional_column_grey_corner.pptx 1 slides
PASS py_optional_column_grey_corner.xlsx 4x2
PASS py_single_column_color_corner.docx 1 pages
PASS py_special_row_color_corner.docx 1 pages
PASS py_special_row_color_corner.pptx 1 slides
PASS py_special_row_color_corner.xlsx 5x5
PASS py_twolevel_column_color_corner.docx 1 pages
PASS py_twolevel_column_color_corner.pptx 1 slides
PASS py_twolevel_column_color_corner.xlsx 7x16
PASS py_twolevel_column_grey_corner.docx 1 pages
PASS py_twolevel_column_grey_corner.pptx 1 slides
PASS py_twolevel_column_grey_corner.xlsx 7x16
PASS py_twolevel_column_mono_corner.docx 1 pages
PASS py_twolevel_column_mono_corner.pptx 1 slides
PASS py_twolevel_column_mono_corner.xlsx 7x16
PASS py_twolevel_row_color_corner.docx 1 pages
PASS py_twolevel_row_color_corner.pptx 1 slides
PASS py_twolevel_row_color_corner.xlsx 18x5
PASS py_twolevel_row_grey_corner.docx 1 pages
PASS py_twolevel_row_grey_corner.pptx 1 slides
PASS py_twolevel_row_grey_corner.xlsx 18x5
PASS py_twolevel_row_mono_corner.docx 1 pages
PASS py_twolevel_row_mono_corner.pptx 1 slides
PASS py_twolevel_row_mono_corner.xlsx 18x5
PASS py_wide_column_color_corner.docx 1 pages
PASS py_wide_column_color_corner.pptx 1 slides
PASS py_wide_column_color_corner.xlsx 4x19
PASS rs_both_both_color_corner.docx 1 pages
PASS rs_both_both_color_corner.pptx 1 slides
PASS rs_both_both_color_corner.xlsx 10x8
PASS rs_both_both_grey_corner.docx 1 pages
PASS rs_both_both_grey_corner.pptx 1 slides
PASS rs_both_both_grey_corner.xlsx 10x8
PASS rs_both_both_mono_corner.docx 1 pages
PASS rs_both_both_mono_corner.pptx 1 slides
PASS rs_both_both_mono_corner.xlsx 10x8
PASS rs_deep_row_color_corner.docx 1 pages
PASS rs_deep_row_color_corner.pptx 1 slides
PASS rs_deep_row_color_corner.xlsx 9x9
PASS rs_five_row_color_band.docx 1 pages
PASS rs_five_row_color_band.pptx 2 slides
PASS rs_five_row_color_band.xlsx 22x9
PASS rs_five_row_grey_band.docx 1 pages
PASS rs_five_row_grey_band.pptx 2 slides
PASS rs_five_row_grey_band.xlsx 22x9
PASS rs_labels_row_grey_corner.docx 1 pages
PASS rs_labels_row_grey_corner.pptx 1 slides
PASS rs_labels_row_grey_corner.xlsx 3x3
PASS rs_long_row_grey_corner.docx 7 pages
PASS rs_long_row_grey_corner.pptx 12 slides
PASS rs_long_row_grey_corner.xlsx 203x3
PASS rs_multilevel_column_color_corner.docx 1 pages
PASS rs_multilevel_column_color_corner.pptx 1 slides
PASS rs_multilevel_column_color_corner.xlsx 7x9
PASS rs_multilevel_column_grey_corner.docx 1 pages
PASS rs_multilevel_column_grey_corner.pptx 1 slides
PASS rs_multilevel_column_grey_corner.xlsx 7x9
PASS rs_multilevel_column_mono_corner.docx 1 pages
PASS rs_multilevel_column_mono_corner.pptx 1 slides
PASS rs_multilevel_column_mono_corner.xlsx 7x9
PASS rs_multilevel_row_color_corner.docx 1 pages
PASS rs_multilevel_row_color_corner.pptx 1 slides
PASS rs_multilevel_row_color_corner.xlsx 11x5
PASS rs_multilevel_row_grey_corner.docx 1 pages
PASS rs_multilevel_row_grey_corner.pptx 1 slides
PASS rs_multilevel_row_grey_corner.xlsx 11x5
PASS rs_multilevel_row_mono_corner.docx 1 pages
PASS rs_multilevel_row_mono_corner.pptx 1 slides
PASS rs_multilevel_row_mono_corner.xlsx 11x5
PASS rs_optional_column_grey_corner.docx 1 pages
PASS rs_optional_column_grey_corner.pptx 1 slides
PASS rs_optional_column_grey_corner.xlsx 4x2
PASS rs_single_column_color_corner.docx 1 pages
PASS rs_special_row_color_corner.docx 1 pages
PASS rs_special_row_color_corner.pptx 1 slides
PASS rs_special_row_color_corner.xlsx 5x5
PASS rs_twolevel_column_color_corner.docx 1 pages
PASS rs_twolevel_column_color_corner.pptx 1 slides
PASS rs_twolevel_column_color_corner.xlsx 7x16
PASS rs_twolevel_column_grey_corner.docx 1 pages
PASS rs_twolevel_column_grey_corner.pptx 1 slides
PASS rs_twolevel_column_grey_corner.xlsx 7x16
PASS rs_twolevel_column_mono_corner.docx 1 pages
PASS rs_twolevel_column_mono_corner.pptx 1 slides
PASS rs_twolevel_column_mono_corner.xlsx 7x16
PASS rs_twolevel_row_color_corner.docx 1 pages
PASS rs_twolevel_row_color_corner.pptx 1 slides
PASS rs_twolevel_row_color_corner.xlsx 18x5
PASS rs_twolevel_row_grey_corner.docx 1 pages
PASS rs_twolevel_row_grey_corner.pptx 1 slides
PASS rs_twolevel_row_grey_corner.xlsx 18x5
PASS rs_twolevel_row_mono_corner.docx 1 pages
PASS rs_twolevel_row_mono_corner.pptx 1 slides
PASS rs_twolevel_row_mono_corner.xlsx 18x5
PASS rs_wide_column_color_corner.docx 1 pages
PASS rs_wide_column_color_corner.pptx 1 slides
PASS rs_wide_column_color_corner.xlsx 4x19
~~~
