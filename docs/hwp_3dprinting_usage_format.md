# 3D프린팅 실태조사 서식 (2025 보고서 제4장 기준)

2026-12-01. 2025 3D프린팅 산업 실태조사 보고서(인쇄용 HWP) 제4장 수요사의 2절 "3D프린팅 활용 현황"을
읽기 전용으로 분석해 표 서식을 뽑았다(한글을 열지 않고 HWP 바이너리를 직접 해석). 제4장 결과표 79개가
같은 서식을 쓴다. 서식 파일: `report_automation_engine/config/hwp_style_3dprinting_usage.json`.

## 문항 구성 (2절 활용 현황)

| 2025 소제목 | 2025 표 | 2026 집계표 |
| --- | --- | --- |
| 1) 3D프린팅 도입/활용기간 | 「표 4-34」 | A1-5 최초 도입/활용시기 구간 (보기가 기간 → 연도 구간으로 바뀜) |
| 2) 3D프린팅 활용방법 | 「표 4-35」 | Q1 3D프린팅 기술 활용 방안 |
| 3) 자체적으로 수행 가능한 프로세스 | 「표 4-36」 | B2 |
| 4) 주로 활용하는 소재 | 「표 4-37」 | B3 |
| 5) 3D프린터 방식 | 「표 4-38~39」 (2분할) | B4 |

문항마다 소제목 상자 → 분석 문단(● 글머리) → 차트 틀(Base 줄 + 그림) → 결과표 순서다.

## 결과표 서식

| 부분 | 2025 서식 |
| --- | --- |
| 표 제목 | 위쪽, 「표 4-n」 + 제목, KoPub돋움체 Bold 10pt, 글자색 BE5B81 |
| Base 줄 | 표 첫 행, 선 없음, 오른쪽 정렬, KoPub돋움체 Medium 8pt 회색 808080, "(Base : 전체, n=827, 단위 : %)" |
| 머리행 | 배경 BE5B81, KoPub돋움체 Bold 9pt 흰 글자, "구 분 / 사례 수(개) / 보기…" 한 줄 |
| 전체 행 | 배경 FBF1F5, 이름 Bold 9pt, 값 Bold 8.5pt, 글자색 262626 |
| 배너(활용 기술·주 사업분야) | 세로 병합, 배경 없음, Bold 9pt |
| 보기 이름 | 배경 없음, KoPub돋움체 Bold 9pt |
| 값 | KoPub돋움체 Medium 8.5pt, 가운데, 소수 1자리(사례수는 정수, 괄호 없음) |
| 선 | 모두 BE5B81. 안쪽 0.12mm, 표 위·아래 0.4mm, 좌우 외곽선 없음 |
| 열 | % 열만 표시(N 열·계 열 없음) |
| 본문 | KoPubWorld돋움체 Light 11pt, 양쪽 정렬, 왼쪽 7.1mm, ● 글머리, 줄간격 160% |
| 용지 | 인쇄용 216×303mm(재단 여백 포함). A4 환산: 좌우 27, 위 17, 아래 12, 머리말·꼬리말 12mm |

## 엔진에 추가한 것

- 문단 서식 `text_color`(선택): 머리행 흰 글자, 표 제목 자홍색.
- 문단 서식 `keep_words`(선택): 한글 어절 단위 줄바꿈 설정을 표 서식에 기록.
- `table_output` 선택 항목: `base_header_text`("구   분"), `count_header_text`("사례수 (개)"),
  `metadata_pattern`("(Base : {base}, n={n}, 단위 : {unit})"), `part_pattern`(" ({index}/{count})"),
  `value_min_units`(값 열 최소 폭, 글자 수 3~8, 기본 5).
- 열 폭: 짧은 배너 이름(6자 이하)은 한 줄 폭 확보, 남는 폭은 머리행 보기명이 꺾이지 않도록 값 열에 먼저 배분.
  사례수 열은 "사례수 (개)"처럼 띄어 쓰면 가장 긴 단어 폭만 차지한다.
- 선택 역할 서식 `표전체`: 보기 이름이 "전체"인 행의 이름·값 칸에 적용. 서식에 없으면 기존과 같다.
- `tools/qa/pct_only_workbook.py`: N/% 쌍 집계표(TableN)를 보고서용 % 표로 바꾼 사본을 만든다.
  `--single-header`(사례수·% 줄을 배너 줄로 합침), `--plain-counts`("(820)" → 820).

- 열 분할: 사례수 열이 보기 열 바로 뒤에 있으면 반복 열에 포함해, 나뉜 표마다 사례수가 나온다(모든 서식 공통).
- `report_automation_engine/survey_narrative.py`: package 분석문을 2025 문체로 다시 쓴다. % 표만 대상이고
  "사용자 수정문"은 그대로 둔다. 문장은 표 표시값만 쓴다.
  - 전체 순위: "{대상}({n}개)을 대상으로 {제목}을 조사한 결과, '1위'가 x%로 가장 높게 나타났으며, 다음으로 … 순으로 나타남"
    (보기 2개면 "'A'가 x%, 'B'가 y%로 나타남", 1순위/1+2순위 표는 기준 문구 추가, 무응답·잘 모름은 순위에서 뺀다)
  - 배너별: "{배너}별로 살펴보면, '보기' 응답이 '행'(x%)과 '행'(y%)에서 타 분야/유형 대비 높게 나타남"
    — 전체보다 10%p 이상 높은 행(사례수 10 이상, '기타' 행 제외) 중 차이가 가장 큰 보기. 없으면 문장 생략.
  - 2025의 해석 문단(시사점)은 만들지 않는다. 사람이 "사용자 수정문"으로 넣는다.

런처의 기본 제공 서식 목록과 C# 검증에는 아직 `표전체`·`text_color`가 없다. 지금은 writer를
`--style-config`로 직접 실행해야 한다.

## 생성 방법 (활용 현황 5문항)

```powershell
.venv\Scripts\python.exe tools\qa\pct_only_workbook.py <TableN.xlsx> outputs\3dp_2026\demand_table_pct1.xlsx --plain-counts --single-header
report_automation_launcher\bin\ReportAutomationLauncher.exe --workbook outputs\3dp_2026\demand_table_pct1.xlsx --output-dir outputs\3dp_2026\pkg_pct1 --output "Excel 산출 시트"
.venv\Scripts\python.exe -m report_automation_engine.survey_narrative <report_package.json> --output <package_narr.json>
# package에서 T0006,T0002,T0012,T0013,T0014만 남긴 뒤
.venv\Scripts\python.exe -m report_automation_engine.hwp_com_writer --package <filtered_package.json> --preflight <preflight.json> `
  --template templates\report_template_basic.hwpx --style-config report_automation_engine\config\hwp_style_3dprinting_usage.json `
  --page-setup outputs\3dp_2026\page_setup_2025.json --output outputs\3dp_2026\3dp_usage_report_draft.hwpx --max-sections 5
```

## 공급사 (2025 보고서 제3장 기준)

2025 제3장(Section7) 결과표는 수요사와 구성이 같고 색만 다르다: 제목·머리행 4888C6, 선 6182D6,
전체 행 EDF5FA, 표 번호 「표 3-n」. 서식 파일: `report_automation_engine/config/hwp_style_3dprinting_supply.json`.
본문 문체는 "3D프린팅 공급기업(n개)을 대상으로 …", 배너는 "산업 유형/세부 산업 유형별로 보면 …"이다.

`pct_only_workbook.py` 추가 옵션(수요사 결과는 그대로):
- `--drop-banner NAME`: 배너 묶음 제거. 공급사 '주력 사업(소분류)'는 "DK 분류 안됨" 1행뿐이라 뺀다.
- `--rename-banner OLD=NEW`: 배너 이름을 2025 표기로 바꾼다.
- `--strip-row-prefix`: "장비제조-3D프린터 국내 제조" → "3D프린터 국내 제조"(같은 표에 "장비제조" 행이 있을 때).
- `--single-header`는 "사례수 | 평균(%) | 평균(%)…"처럼 측정값 이름만 반복되는 둘째 머리행도 지운다.

`survey_narrative.py` 추가: `--group-label 배너=표기`, '01)자동차' 같은 번호 접두어 제거, '평균(%)' 머리행은
위 줄 보기명 사용, 평균·합계 열은 순위에서 제외, 1+2+3순위 기준 문구, 질문형 제목은 따옴표로 인용,
보기 30% 이상이 '.2'·'100.000' 같은 원값인 표는 분석문을 만들지 않는다. 조사는 괄호 앞 단어를 따른다
("'수도권(서울,인천,경기)'이").

```powershell
.venv\Scripts\python.exe tools\qa\pct_only_workbook.py <공급사 Table(N %).xlsx> outputs\3dp_2026_supply\supply_table_pct2.xlsx --plain-counts --single-header `
  --drop-banner "주력 사업(소분류)" --rename-banner "주력 사업(대분류)=산업 유형" `
  --rename-banner "주력 사업(중분류)=세부 산업 유형" --rename-banner "주력 사업(장비)=장비 사업 유형" --strip-row-prefix
# 런처로 package 생성 후(단위는 원본 N/% 통합표 package에서 가져옴)
.venv\Scripts\python.exe -m report_automation_engine.survey_narrative <package> --output <package_narr> --population "3D프린팅 공급기업"
# writer: --style-config report_automation_engine\config\hwp_style_3dprinting_supply.json
```

### 보고서 사용본 (자체 수정 집계표, 2026-12-07)

`TABLE_..._공급사_261207_정리본_배너변환_보고서사용.xlsx`는 INDEX 시트에 '실사용' 표 79개만 남기고, 배너를
2025처럼 "■ 장비제조 | 소계, 3D프린터 국내 제조 …"로 바꾼 집계표다. 배너 이름 변경·접두어 제거가 필요 없다.

- `pct_only_workbook.py`: 0을 숨기는 숫자 서식("####.0" → ".5")에 0을 붙인다. N/% 쌍이 아닌 표는 머리행 병합
  ("합계" ↔ "평균(명) | 합계(명)")을 그대로 옮기고, 아래 줄에만 있는 "사례수"는 두 줄 병합으로 올린다.
- `survey_narrative.py`:
  - `--subtotal-group`/`--detail-group`: 소계 행은 "산업 유형별로…'장비제조'", 나머지 행은 "세부 산업 유형별로…"로 쓴다.
  - `--amount-tables`: 명·억원 평균/합계 표도 "평균 4.9명으로 나타났으며, '고급'이 2.3명으로 가장 높고…"로 쓴다.
  - `--drop-raw-value-text`: 원값 분포 표(매출액·R&D 원값)는 런처 문장('.2'·'100.000' 인용)을 지운다.
- writer: Excel 붙여넣기 행 높이 추정에서 공백 폭을 줄였다("3D프린터 국내 제조" 행이 2줄 높이로 잡히던 문제).

```powershell
.venv\Scripts\python.exe tools\qa\pct_only_workbook.py <보고서사용.xlsx> outputs\3dp_2026_supply_report\supply_report_pct.xlsx --plain-counts --single-header
# 런처로 package 생성 후(단위는 원본 package에서)
.venv\Scripts\python.exe -m report_automation_engine.survey_narrative <package> --output <package_narr> --population "3D프린팅 공급기업" `
  --subtotal-group "산업 유형" --detail-group "세부 산업 유형" --group-label "주력 사업(장비)=장비 사업 유형" --amount-tables --drop-raw-value-text
```

검증(2026-12-07, 로컬): 79개 절·224개 표, 오류 0, numcheck 20,961개 값 불일치·누락 0. 문장 재작성 74,
런처 문장 유지 1(T0001), 원값 분포 표 4개(T0030·T0031·T0033·T0043)는 문장 없음 — 직접 작성해야 한다.
첫 실행은 T0060 스타일 단계에서 `TableRightCell` COM 실패로 멈췄고, 같은 `--recovery`로 이어서 완료했다.

## 2025와 아직 다른 점

- `header_break_hints`: 열보다 긴 머리행 보기명을 "(", "_" 앞, "/" 뒤, 띄어쓰기에서 직접 줄을 나눈다
  ("출력(프린팅)" → "출력 / (프린팅)"). 한글이 표 칸에서는 `keep_words`(어절 줄바꿈)를 따르지 않아서다.
  한 덩어리가 열보다 긴 경우("시뮬레이션", "분말베드융해")는 여전히 글자 단위로 꺾인다.
- B4(9개 보기)는 2개 표로 나뉜다(2025도 2분할).
- 소제목 상자("1) …")와 차트(그림)가 없다. 표 아래 "출처: 원본 집계표 (Sheet1!…)"가 붙는다.
- 표지 제목이 파일명으로 나온다.

## 검증 (2026-12-01, 로컬)

- `pytest tests`: 383 통과, 1 건너뜀.
- 5문항 생성 3분, 오류 0, 표 6개(B4 2분할). `tools/qa/numcheck.py`: Excel↔package 546값, package↔HWPX 546값 불일치 0.
- 전체 168문항 생성 1시간 49분, 오류 0, 표 225개(32문항 가로 분할), 226쪽. numcheck 17,182값 불일치 0.
  경고: 11개 표가 클립보드 붙여넣기 실패로 셀 단위 쓰기로 대체(값은 일치).
- 사례수 반복·새 분석문 반영 후 6문항 표본(v8): 3분, 오류 0, 표 8개, numcheck 602값 불일치 0. 분석문 168개 중 159개 재작성
  (9개는 단위 "명" 표 등이라 기존 문장 유지). `pytest tests`: 390 통과, 1 건너뜀.
- 같은 조건 전체 168문항(v2): 약 2시간 9분(시간 제한으로 164문항에서 멈춘 뒤 recovery로 이어 씀), 오류 0,
  표 230개, 231쪽, numcheck 17,182값 불일치 0. 클립보드 실패 경고 없음.
  보유대수 표(1대~88대처럼 대수별 보기)는 최대 6개 표로 나뉜다. 2025는 합계·평균으로 요약했다.
- 공급사(2026-12-02): 집계표 109개(373개사). 분석문 78개 재작성, 31개 기존 문장 유지(명·억원 단위 표,
  원값 분포 표). 5문항 표본 2분 10초, 오류 0, 표 6개, numcheck 576값 불일치 0.
  클립보드 붙여넣기는 표본에서 모두 실패해 셀 단위 쓰기로 대체(값 일치). `pytest tests`: 393 통과, 1 건너뜀.
  전체 109문항(v1): 2시간 51분, 오류 0, 표 345개(52문항 가로 분할), numcheck 32,344값 중 HWPX 누락 0.
  Excel↔package 1건: T0054 매출액 421384.4999…(엑셀 표시 421,384)을 package가 421,385로 반올림(부동소수 오차).
  클립보드 실패 경고 53건(셀 단위 쓰기로 대체, 값 일치).
- 공급사 261207 집계표(2026-12-07): 109개 그대로, 24개 표 값 수정. '2%'·'100%'도 원값으로 보도록 바꿔
  분석문 76개 재작성, 33개 기존 문장 유지. 5문항 표본 3분 16초, numcheck 576값 불일치 0.
  전체 109문항 3시간 13분, 오류 0, 표 347개, numcheck 32,543값 HWPX 누락 0
  (Excel↔package는 T0054 반올림 1건 그대로). 클립보드 실패 1건.
