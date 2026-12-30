# 투자 리서치 · 인뎁스 · 데일리 브리핑 자동화 시스템 운영 가이드 & 작업 이력

> 📌 **문서 목적**
> - 본 문서는 현재 워크스페이스(`/Users/jeongwoo/Documents/GitHub/investment-research`)의 **모든 자동화 파이프라인, Notion DB 스키마·ID, 로컬 스크립트, 예외 해결 규칙 및 작업 이력**을 정리한 마스터 런북임.
> - 대화 세션이 초기화(`/clear`)되거나 다른 AI 에이전트가 작업을 이어받더라도, 본 문서와 [`AGENTS.md`](../AGENTS.md)를 읽으면 **동일한 구조·문체·품질의 결과물**을 재현할 수 있도록 작성됨.
> - **최종 갱신**: 2026-12-27 KST

---

## 1. 핵심 운영 원칙 (모든 AI 공통 준수)

1. **문체 및 서식 ([`AGENTS.md`](../AGENTS.md) 기준)**
   - 전체 문서 **`-음슴체`** 통일 (`~함`, `~임`, `~됨`, `~봄`).
   - Notion 취소선(`<s>`) 오작동 방지: 범위 `~` 앞뒤에 **반드시 공백**을 둠 (`4.00 ~ 4.25%`), 숫자 앞 근사치는 `약 `으로 표기 (`약 $8.5B`).
   - Notion 본문 내 `$` 기호는 `\$`로 이스케이프함 (`\$8.5B`, `\$100`).
   - `<details>` 토글 사용 금지(모두 펼침), 표 셀 내 긴 URL 노출 금지(`[매체](URL)` 또는 `[1]` 표기).
2. **차트·도표 원칙 (자체 생성 금지)**
   - Matplotlib 등으로 차트를 직접 그리지 않음. 반드시 PDF/원문에서 PIL 크롭·추출한 **원문 도표**를 `read_file`로 직접 시각 검수(잘림·여백·무관 배너 제거)한 뒤 첨부함.
   - 단, 매우 중요하고 PDF/원문에 차트, 도표가 없을 경우에 한해서 차트/도표를 생성하여 첨부함.
3. **Delta-Only · Zero Omission**
   - 데일리 브리핑은 직전 브리핑 이후 **새로 발생한 변화(Delta)만** 수록하고 변동 없는 섹터는 생성 스킵함.
   - 인뎁스 리포트는 원문 수치·근거·리스크·여담을 누락 없이 재구조화(`Fact → Why → So What`)함.

---

## 2. Notion 데이터베이스 구조 & ID 매핑 (추측 금지)

모든 DB는 `001 투자 / 투자 연구·판단·복기` (`3f721589-12fb-81df-bf56-ce1bb00b0402`) 하위에 위치함.

| 메뉴명 | 용도 | Page/DB ID | Data Source ID (`collection://...`) | 핵심 속성 & 정렬 |
| --- | --- | --- | --- | --- |
| **투자 기록** | 네온(CIO) 데일리 종합 코멘트, 주간 IC 복기, 사용자 수기 판단·매매 | `d4c93f98fcc240e0ab635acfec51cb77` | `collection://84d91373-365f-4695-9e0d-64b1cbb7ce68` | `제목`, `유형`(`리포트`·`복기`·`공부`·`변화`·`판단`·`매수`·`매도`), `대상` |
| **기업·산업 노트** | 보유·관찰 종목 및 산업별 현재 생각 (`대상` Relation 타깃) | `251f92aa52304d35b241547c7c4c161a` | `collection://19198416-3db8-423b-a5eb-cc1de169358b` | `보유`·`관찰` 종목 및 산업 페이지 |
| **인뎁스** | 증권사 산업 인뎁스 리포트 아카이브 (카드 뷰) | `4382158912fb8134ae4cf9cb1443386a` | `collection://43821589-12fb-816e-83b6-000b3c017736` | `제목`, **`date:리포트 작성일:start`**(`DESC` 정렬), `섹터`(`반도체`·`지주사`·`2차전지`·`전력기기`·`조선`·`우주`·`로봇`·`보안`·`화장품`·`기타`), `증권사`, `대상`, `한 줄 결론` |
| **섹터 브리핑** | 매일 05:10 5+1 섹터별 헬륨 상세 리포트 (카드 뷰) | `4382158912fb817c9c8eecb74e332bf6` | `collection://43821589-12fb-8180-b652-000b2c7fea53` | `제목`, **`date:기준일:start`**(`DESC` 정렬), `섹터`(`메모리`·`지주사`·`PCB`·`전력기기`·`보안`·`신규주도섹터`, 과거 `ESS` 아카이브 유지), `대상`, `한 줄 요약` |

---

## 3. 자동화 스케줄러(`launchd`) · 복수 계정 · 네트워크 복구 구조

macOS `~/Library/LaunchAgents/`에 4개의 에이전트가 등록되어 로컬 맥북 환경에서 동작함.

| Launchd 라벨 | 실행 주기 / 트리거 | 실행 스크립트 | 역할 |
| --- | --- | --- | --- |
| `com.jeongwoo.daily-sector-briefing` | 매일 `05:10` KST | `scripts/runners/run_daily_briefing.sh` | 정량 스냅샷(`fetch_quant_snapshot.py`) + inbox 스캔 + `agy` 데일리 5+1 브리핑 실행 |
| `com.jeongwoo.wisereport-indepth-watcher` | 매 30분 (`1800s`) | `scripts/runners/watch_wisereport_indepth.sh` | WiseReport DB/Google Drive 신규 산업 인뎁스 감지(`detect_wisereport_indepth.py`) 후 자동 추출·업로드 |
| `com.jeongwoo.weekly-ic-review` | 매주 일요일 `09:00` KST | `scripts/runners/run_weekly_review.sh` | 주간 적중률 복기 + Red-Team(-30% 프리모템) + 피어 팩 순환 점검 |
| `com.jeongwoo.network-catchup` | 네트워크 변경(`WatchPaths`) + `300s` 주기 + 부팅 시(`RunAtLoad`) | `scripts/runners/run_network_catchup.sh` | 오프라인/잠자기/쿼터 실패로 밀린 작업을 네트워크 재연결·계정 전환 직후 즉시 재실행 |

### 복수 계정 전환 & 네트워크 복구 메커니즘 (`scripts/runners/lib_common.sh`)
- **현재 로그인 계정 자동 사용**: 모든 셸 스크립트가 `/Users/jeongwoo/.local/bin/agy`를 직접 호출하므로, 사용자가 `agy login` 또는 앱에서 계정을 전환하면 다음 실행(및 대기 작업 재시도)부터 **현재 로그인된 계정**으로 즉시 실행됨. 실행 전 `agy usage` 요약이 로그에 기록됨.
- **오프라인·실패 재시도 마커 (`scripts/logs/state/`)**:
  - 네트워크 미연결(`check_network` 실패) 또는 `agy` 비정상 종료(`EXIT_CODE != 0`) 시 `*.pending` 파일을 남김.
  - 정상 완료(`EXIT_CODE == 0`) 시 `daily_briefing_YYYYMMDD.done`, `weekly_review_YYYY_WVV.done`을 기록하고 `.pending`을 제거함.
  - Wi-Fi/네트워크가 복구되거나(`NetworkInterfaces.plist`, `com.apple.airport.preferences.plist`, `resolv.conf` 감시) 5분 주기 체크에서 `.pending` 또는 당일 스케줄 누락이 감지되면 `run_network_catchup.sh`가 즉시 해당 작업을 실행함.
  - 모든 스크립트는 `/tmp/com.jeongwoo.*.lock` 디렉터리 락으로 중복 실행을 방지함.

---

## 4. 표준 재현 SOP (새 AI 세션용)

### A. 인뎁스 리포트 1편 처리 & Notion `인뎁스` DB 업로드 SOP
1. **원문 추출**: `python3 scripts/indepth/extract_indepth_pdf.py "<PDF경로>"` 실행 (`리서치/인뎁스리포트/assets/<slug>/extracted_text.md`, `manifest.json` 생성).
   - *주의*: Google Drive 클라우드 미동기화 PDF(`Errno 11`)는 샌드박스 밖에서 접근(`BypassSandbox: true`)해 로컬로 읽어야 함.
2. **도표 선별 & 시각 검수**: `manifest.json`의 후보 페이지/이미지를 참고해 핵심 도표 4 ~ 6종을 `clean_charts/`로 크롭하고, 반드시 `read_file`로 이미지를 열어 가독성·잘림 여부를 검수함.
3. **로컬 정리본 저장**: `리서치/인뎁스리포트/(YYYYMMDD) [네온 정리 · <섹터>] <제목> (<증권사>).md`에 `-음슴체`로 저장.
4. **Notion 이미지 업로드 (`BypassSandbox: true` 필수)**:
   - 각 PNG마다 `notion-create-file-upload` 호출 → `upload_url`과 `file-upload://<id>` 획득(유효시간 약 15분).
   - 샌드박스 프록시는 Notion 파일 업로드 엔드포인트(`api.notion.com/v1/mcp/file_uploads/...`)를 차단하므로 **반드시 `BypassSandbox: true`** 환경에서 `requests.post(upload_url, files={"file": ...})`로 업로드함.
5. **Notion `인뎁스` DB 페이지 생성**:
   - 대상 DB: `data_source_id: "43821589-12fb-816e-83b6-000b3c017736"`
   - 속성: `제목`, `date:리포트 작성일:start` (`YYYY-MM-DD`), `섹터`, `증권사`, `대상`, `한 줄 결론`.
   - *Tip*: `notion-create-pages`에서 한 번에 큰 본문/복합 속성 전달 시 오류가 나면, 먼저 `제목`으로 빈 페이지를 생성한 뒤 `notion-update-page`(`update_properties` + `replace_content`)로 분리 적용하면 100% 안정적으로 처리됨.
   - 본문 내 도표는 `<image source="file-upload://<id>">캡션</image>` 태그로 삽입함.

### B. 데일리 5+1 브리핑 & 종합 코멘트 업로드 SOP (`scripts/prompts/daily_briefing_prompt.txt`)
1. `fetch_quant_snapshot.py` 결과(`scripts/logs/quant_snapshot_latest.md`)와 `리서치/인뎁스리포트/` 신규 추출본 확인.
2. 변동이 있는 5+1 섹터만 `리서치/섹터분석/` 하위 폴더(`리서치/섹터분석/메모리/`, `리서치/섹터분석/지주사/`, `리서치/섹터분석/PCB/`, `리서치/섹터분석/전력기기/`, `리서치/섹터분석/보안/`, `리서치/섹터분석/신규주도섹터/`)에 저장하고, 각각 **`섹터 브리핑` DB**(`43821589-12fb-8180-b652-000b2c7fea53`)에 업로드(`date:기준일:start`, `섹터`, `대상`, `한 줄 요약`)하여 Notion URL 확보.
3. 네온(CIO) & 글로벌 3대 데스크 종합 코멘트를 `리서치/종합코멘트/(YYYYMMDD) CIO · 글로벌 3대 데스크 종합 코멘트.md`에 저장하고 **`투자 기록` DB**(`84d91373-365f-4695-9e0d-64b1cbb7ce68`, `유형: "리포트"`)에 딱 1개 페이지로 업로드.
4. `종합코멘트` 본문의 **`⚡ 1분 출근길 5줄 요약`** 바로 아래에 **`📌 5+1 섹터별 헬륨 상세 리포트 바로가기`** 콜아웃을 두고 당일 `섹터 브리핑` 페이지 `<mention url="https://app.notion.com/p/...">` 링크를 삽입함.
5. `대시보드/daily_briefing_log.md` 하단에 실행 결과 1줄 누적 기록.

### C. 섹터 시나리오별 손익비 · 가치투자 심층 리포트 SOP (`.agents/skills/sector-risk-reward-playbook/` · `대시보드/투자아이디어_라이브러리.md`)
- 신규 섹터 분석 또는 기존 섹터 리포트 업그레이드 시 반드시 [`.agents/skills/sector-risk-reward-playbook/SKILL.md`](../.agents/skills/sector-risk-reward-playbook/SKILL.md)와 참조 가이드 3종([`value_investing_framework.md`](../.agents/skills/sector-risk-reward-playbook/references/value_investing_framework.md) · [`factcheck_checklist.md`](../.agents/skills/sector-risk-reward-playbook/references/factcheck_checklist.md) · [`memory_sector_adaptation.md`](../.agents/skills/sector-risk-reward-playbook/references/memory_sector_adaptation.md)), 그리고 살아있는 투자 아이디어 진화 원장([`대시보드/투자아이디어_라이브러리.md`](../대시보드/투자아이디어_라이브러리.md))을 로드해 실행함.
- **가치투자 본질 우선 원칙 (`2026-12-27` 보강)**: 본문은 **가치사슬 이익 지도 · 자본 사이클 · `해자 × 안전마진` 4군 분류 및 주력 투자 아이디어 유형**을 서두에 배치하고, 개별 기업은 **`사업의 내용(4 ~ 5년 순풍·수익 방정식·영업 레버리지·협상력·회계 정직성)` · `타사 대비 차별성 & 경제적 해자(상황적 독점 포함·방향성·1:1 이기는 영역 vs 지는 영역)` · `가치투자 아이디어(7대 유형 부합/미부합·절대 수익률 10%+·투명 계단·시장의 오해·버핏 매도 3원칙)`**에 지면의 `75 ~ 80%`를 배정함. 본문 재무는 **핵심 5개년 수익력 요약표 + 5대 재무 위험 체크포인트(`🟢/🟡/🔴`)** 중심으로 압축하고, 세부 회계 3단 검산·주식수 원장은 동반 팩트체크 리포트 및 엑셀 Sheet 7로 분리함. 매 섹터 분석과 주간 복기마다 검증된 수익 패턴·실패 교훈(운 vs 아이디어 귀인 분리)을 `대시보드/투자아이디어_라이브러리.md`에 누적 발전시킴.

---

## 5. 주요 작업 이력 (2026-12-16 ~ 2026-12-27)

1. **1개월 산업 인뎁스 리포트 58편 백필 완수**
   - 쿼터 소진·Google Drive 추출 오류(`#17`, `#50`)·임시 페이지 이미지 누락(`#42`~`#45`)을 모두 해소하여 `58 / 58`건(`failed: 0`) 로컬 `.md` + 원문 도표 5종 + Notion 업로드 완료 (`리서치/인뎁스리포트/backfill_progress.json` 기준).
2. **복수 계정 & 네트워크 재연결 자동 실행 구조 구축**
   - `scripts/runners/lib_common.sh`, `scripts/runners/run_network_catchup.sh`, `scripts/launchd/com.jeongwoo.network-catchup.plist` 신설 및 3대 실행 스크립트(`run_daily_briefing.sh`, `watch_wisereport_indepth.sh`, `run_weekly_review.sh`) 보강 완료.
3. **Notion `인뎁스` 전용 카드 DB 분리 및 정렬 적용**
   - `투자 연구·판단·복기` 하위에 `인뎁스` DB(`43821589-12fb-816e-83b6-000b3c017736`) 신설, `📊 인뎁스 카드` 뷰(`SORT BY "리포트 작성일" DESC`) 생성.
   - 기존 `투자 기록`에 있던 인뎁스 59건(백필 58 + 12/10 iM증권 1) 전량 이관 및 `리포트 작성일`·`섹터`·`증권사` 기입 완료.
4. **Notion `섹터 브리핑` DB 분리 및 데일리 브리핑 바로가기 링크 연결**
   - `투자 연구·판단·복기` 하위에 `섹터 브리핑` DB(`43821589-12fb-8180-b652-000b2c7fea53`) 신설, `🗂️ 섹터별 브리핑 카드` 뷰(`SORT BY "기준일" DESC`) 생성.
   - `12/15`(4건)·`12/16`(6건) 이관 및 `12/17`(6건) 신규 업로드(총 16건), `12/16`·`12/17` 종합 코멘트 본문 상단에 5+1 바로가기 링크 삽입 완료.
   - `scripts/prompts/indepth_auto_prompt.txt`, `scripts/prompts/daily_briefing_prompt.txt`, `AGENTS.md` 최신 규칙 반영 완료.
5. **`.txt` 정리 전용 폴더 신설 및 5+1 섹터 재편 (`ESS → 지주사`, 2026-12-24)**
   - 워크스페이스 루트에 `콘텐츠/텍스트정리/` 폴더를 신설해 기존 `.txt` 원본 2건과 해당 `정리.md` 2건을 함께 이관하고 `AGENTS.md` 기본 경로 규칙에 반영함.
   - `지주사/` 폴더를 신설해 12/24 지주사 시나리오별 손익비 투자 리포트를 Day-0 기준선으로 이관하고, 과거 `ESS/` 폴더는 아카이브로 보존함. *(2026-12-28: `리서치/섹터분석/` 통합 폴더로 7개 섹터 폴더 전체 이관 완료)*
   - 데일리 브리핑 프롬프트(`daily_briefing_prompt.txt`), 자동 인쇄(`print_daily_briefing.py`), 정량 스냅샷(`fetch_quant_snapshot.py` — CJ·삼성물산·한솔홀딩스·HDC·두산·F&F홀딩스·삼성화재 편입 / BE·삼성SDI 제외), 주간 복기(`weekly_review_prompt.txt`, `리서치/주간복기/README.md`), 와이즈리포트 인뎁스 감시(`wisereport_indepth_config.json`, `indepth_auto_prompt.txt`), `RESEARCH_SOURCES.md`, `대시보드/thesis_tracker.md`, `대시보드/quant_dashboard.md`, Notion `섹터 브리핑`·`인뎁스` DB `섹터` 옵션을 `지주사` 중심으로 일괄 전환함.
6. **섹터 분석 플레이북 가치투자자 관점 전면 보강 & 인쇄 스크립트 상대 경로 보정 (`2026-12-27`)**
   - `.agents/skills/sector-risk-reward-playbook/references/value_investing_framework.md`를 신설하고 `SKILL.md`에 통합해, 향후 모든 섹터 분석에서 **사업의 내용(수익 방정식·반복성·협상력·3 ~ 5년 동인)·타사 대비 차별성/경제적 해자(원천·방향성·이기는 영역 vs 지는 영역)·7대 가치투자 아이디어 유형 부합/미부합(오인 경계·불성립) 판정 및 가치투자 아이디어(시장의 오해·정상화 수익력·안전마진·시간의 편·수익 원천 분해)** 비중을 대폭 강화하고, 본문 재무는 **5대 재무 위험 체크포인트(`🟢/🟡/🔴`)** 중심으로 재설계함(세부 회계 검산은 팩트체크 리포트·엑셀 Sheet 7 전담).
   - `scripts/media/print_daily_briefing.py`에 `.md` 파일 디렉터리 기준 상대 이미지 경로 탐색(`base_dir=path.parent`), 이스케이프 `\*`, 괄호 포함 URL 링크 파싱을 보정함.
