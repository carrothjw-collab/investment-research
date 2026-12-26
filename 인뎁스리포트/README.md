# 🧪 인뎁스(In-Depth) 산업 리포트 분석 파이프라인 (`하이드로젠 추출 → 네온 최종 편집`)

> 📌 **사용법 (3가지 경로 모두 자동 지원)**:
> 1. **와이즈리포트 자동 감시 (매 30분 · `com.jeongwoo.wisereport-indepth-watcher`)**: `InvestBot` 와이즈리포트 수집 저장소(`research-feed.sqlite3` + Google Drive `WiseReport`)에 신규 **관심 산업 인뎁스 리포트**(`report_type = industry`, Weekly/Databook 제외, 25쪽+ 또는 표지 `In-Depth/인뎁스/심층` 15쪽+)가 들어오면 [`detect_wisereport_indepth.py`](file:///Users/jeongwoo/Documents/GitHub/record%20to%20text/scripts/detect_wisereport_indepth.py)가 자동 감지해 `inbox/`로 복사하고 **하이드로젠 → 네온 → Notion `투자 기록` (`유형: 공부`) → `InvestBot` 리서치앱 `산업` 탭**까지 무인 실행함. *(산업 목록·페이지 기준은 [`wisereport_indepth_config.json`](file:///Users/jeongwoo/Documents/GitHub/record%20to%20text/scripts/wisereport_indepth_config.json)에서 언제든 수정 가능)*
> 2. **직접 던져두기**: 텔레그램·증권사에서 받은 **산업 인뎁스 PDF 파일**을 [`인뎁스리포트/inbox/`](file:///Users/jeongwoo/Documents/GitHub/record%20to%20text/%EC%9D%B8%EB%8E%81%EC%8A%A4%EB%A6%AC%ED%8F%AC%ED%8A%B8/inbox/) 폴더에 넣어두면 다음 날 새벽 05:10(또는 즉시 요청 시) 자동 처리됨.
> 3. **매일 05:10 자동 발굴**: 당일 공개된 글로벌/국내 주요 산업 인뎁스 리포트도 함께 점검함.

---

## 🔄 역할 분담

| 담당 | 역할 | 출력물 |
| :---: | --- | --- |
| **🧪 하이드로젠 (사원)** | ① PDF(`extract_indepth_pdf.py`)·웹 원문에서 텍스트·수치·핵심 도표/그림 추출<br>② `read_file`로 모든 그림을 직접 시각 검수해 로고·무관한 배너 제거<br>③ 기존 시장 통념 대비 **달라진 핵심 논지·밸류체인 변화·리스크** 1차 추출 | `인뎁스리포트/assets/<리포트명>/`<br>`인뎁스리포트/(YYYYMMDD) [하이드로젠 추출] <제목>.md` |
| **🧠 네온 (CIO)** | ① 하이드로젠 추출본과 검수 완료 도표를 받아 **3분 이해 구조(`Fact → Why → So What`)**로 최종 편집<br>② 내 보유(`삼성전자·티엘비·파마리서치`)·관찰 종목에 미치는 직접 함의 도출<br>③ 매일 아침 `종합코멘트` 내 핵심 요약 연결 + 필요 시 Notion `투자 기록` DB에 도표 포함 독립 인뎁스 정리 페이지 업로드 | `인뎁스리포트/(YYYYMMDD) [네온 정리] <제목>.md`<br>Notion `투자 기록` DB (`유형: 리포트`) |

> ⚠️ **도표 원칙**: 차트를 직접 생성(Matplotlib 등)하지 않고, **반드시 인뎁스 리포트 원문에 실린 도표·그림만** 추출·검수해 원문 출처·페이지 번호와 함께 수록함.
