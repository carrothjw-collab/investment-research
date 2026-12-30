# 투자 리서치 OS v2.0 업그레이드 로드맵 (`UPGRADE_ROADMAP`)

> 📌 **목적**: Phase 0 ~ 4를 1단계씩 순차 구현·검증하면서 중간 수정 중에도 **현재 위치와 다음 스텝을 절대 잃어버리지 않기 위한 영구 진행 트래커**임.
> - **워크스페이스 경로**: `/Users/jeongwoo/Documents/GitHub/investment-research` *(2026-12-28 `record to text` → `investment-research` 변경 완료)*
> - **지휘 모델 권장**: 구현·연동 `Orchestrator (Neon)` 또는 `Gemini Neon (High)` · 평일 데일리 `Gemini Helium (High)` · 일요일 주간복기 `Gemini Neon (High)`
> - **텔레그램 긴급 알람**: 현재 **기본 OFF** (며칠간 로그 파일 출력 품질 검증 후 `--notify-telegram` ON 여부 결정)

---

## 📍 전체 진행 현황

- [x] **Phase 0 — 워크스페이스 무중단 폴더 리네임 (`record to text` → `investment-research`)** *(2026-12-28 완료)*
  - [x] 내부 빈 중복 폴더 정리 및 폴더명 변경
  - [x] `scripts/*.sh` · `scripts/*.py` 동적 상대 경로 전환 (`WORKDIR` / `OUT_PATH`)
  - [x] `scripts/*.plist` · `~/Library/LaunchAgents/*.plist` 5개 갱신 및 `launchctl` 재등록
  - [x] `InvestBot/research/mobile_api.py` 29행 `INDEPTH_DIR` 기본 경로 동기화
  - [x] 잔여 `"record to text"` 참조 0건 검증 및 셸/파이썬 문법 검증 완료

- [x] **Phase 1 — 단일 SSOT · `InvestBot` 공시/현물/수출/수급 연동 · 일관성 거버넌스 · 주말 다이어트** *(2026-12-28 완료 · 로그 검토 대기)*
  - [x] `UPGRADE_ROADMAP.md` 영구 트래커 신설
  - [x] `대시보드/universe_registry.json` (5대 섹터 → 29개 세부 분야 Pool + 75종 정본 앵커 잠금 + 통일 `20/50/30` + 지주사 확률 통일 브릿지 기록)
  - [x] `scripts/data/fetch_dart_filings.py` (`InvestBot/.env` `DART_API_KEY` + `dart_scraper.py` 재사용 + 가치투자 3단계 분류)
  - [x] `scripts/data/fetch_quant_snapshot.py` 업그레이드 (`92/92` 전 종목 + 전 섹터 `P1.0` 레이더 + 실시간 `Base R/R · EV` + 외인/기관 5D 수급 `22종` + `InvestBot` DRAM 현물가/관세청 캐시 연동)
  - [x] 주말 운영 다이어트 (`일요일 05:10 스킵 → 09:00 통합`, `토요일 05:10 1분 Lite`) + `daily_briefing_prompt.txt` · `weekly_review_prompt.txt` 반영
  - [x] `SKILL.md` · `factcheck_checklist.md`에 **Anchor-and-Bridge 4대 규율**(`±5%` 4요인 브릿지 · `±10%` 무근거 드리프트 반려권) 반영
  - [x] 실측 자동 수집 테스트 통과 (`quant 92/92`, `DART 61사/11건`, `zsh -n` / `py_compile` 통과)

- [x] **Phase 2 — 4대 섹터 전용 밸류에이션 보정 모듈 · 5대 섹터 지식교과서 · 주간 지식 복리 증류** *(2026-12-28 완료)*
  - [x] `power_sector_adaptation.md` · `holding_sector_adaptation.md` · `pcb_sector_adaptation.md` · `security_sector_adaptation.md` (`SKILL.md` 연동)
  - [x] 5대 섹터 `00_<섹터>_섹터_지식교과서.md` (58편 인뎁스 + 5대 정본 증류 초판 `v1.0`)
  - [x] 4대 섹터 `<섹터>_주간_팔로업_트래커.md` + 누락 피어팩 3종(`05_전력기기`, `06_지주사`, `07_보안`)
  - [x] `weekly_review_prompt.txt` (`Step 4-B` 전 섹터 팔로업 · `Step 4-C` 주간 지식 증류 · `Step 5-B` 차주 지정가 주문표 & 30초 복기 질문 2개) + `indepth_auto_prompt.txt` (`knowledge_candidates.md` 큐)

- [x] **Phase 3 — 실전 실행 도구 & `InvestBot` FnGuide 연동 `4Q26` 어닝 5분 해부기** *(2026-12-28 완료)*
  - [x] 섹터 정본 최상단 `1페이지 실전 주문 카드` · 영업 레버리지 3단 표 · 과거 불황 MDD 의무화 (`SKILL.md` · `value_investing_framework.md`)
  - [x] `scripts/data/fetch_earnings_pack.py` (`InvestBot` FnGuide 컨센서스 파서 & `valuation_bands.py` 재사용 · `User-Agent` 보정 + `OP 괴리%`) + `pre_trade_and_earnings_templates.md` (`60초 Pre-Trade Gate` · `4Q26 어닝 5분 해부기`)

- [x] **Phase 4 — 크로스-섹터 자본배분 엑셀 · 일요일 자동 시세 갱신 · 모바일/텔레그램 확장** *(2026-12-28 완료)*
  - [x] `scripts/excel/refresh_excel_prices.py` (5개 섹터 + 통합 `.xlsx` 7개 시트 / 156셀 `0 misses` 갱신 + `run_weekly_review.sh` `STEP 0-B` 연동)
  - [x] `scripts/excel/build_portfolio_excel.py` 크로스-섹터 조종석(`크로스섹터_조종석` 75종 SSOT 통합 + 보유/지주사 `12/27`·`20/50/30` 정본 동기화)
  - [x] 텔레그램 OpenDART 긴급 푸시 ON (`--notify-telegram` + 중복 발송 방지 캐시) · Oracle `/state/research_os` 동기화 · `InvestBot` `/api/v1/mobile/research-os` 배포 · Fold 8 앱 `레이더·교과서` 탭 업데이트

---

## 📝 사용자 수정 · 피드백 메모 *(자유 기록 — 자동 덮어쓰기 금지)*

- `2026-12-28`: Phase 0(`investment-research` 변경) 완료. 텔레그램 알람은 로그 먼저 확인 후 결정.
