# investment-research

매일 `05:10` KST 자동 데일리 섹터 브리핑, 와이즈리포트 인뎁스 리포트 자동 분석, 주간 IC 복기 및 시나리오 손익비 시뮬레이터를 운영하는 투자 리서치 워크스페이스입니다.

## 폴더 구조

```text
investment-research/
├── README.md                    # 저장소 전체 안내 (현재 문서)
├── AGENTS.md                    # AI 에이전트 작업 규칙 · 문체 · 리서치 원칙
├── docs/                        # 운영·로드맵·출처 문서
│   ├── PIPELINE_RUNBOOK.md      # 자동화 마스터 런북 & Notion DB ID 매핑
│   ├── RESEARCH_SOURCES.md      # Tier-1 1차 정보·공시·리서치 기본 출처
│   └── UPGRADE_ROADMAP.md       # 고도화 로드맵
├── 대시보드/                     # 단일 진실 원천(SSOT) 트래커 · 통합 시뮬레이터
│   ├── universe_registry.json   # 전 섹터 종목 · Locked 밸류에이션 앵커
│   ├── quant_dashboard.md       # 자동 갱신 정량 스냅샷 대시보드
│   ├── thesis_tracker.md        # 핵심 투자 가설 · Kill-Switch 트래커
│   ├── daily_briefing_log.md    # 데일리 · 인뎁스 실행 로그
│   ├── 투자아이디어_라이브러리.md
│   └── 보유종목_시나리오_손익비_시뮬레이터.xlsx
├── 리서치/                       # 핵심 리서치 산출물
│   ├── 섹터분석/                 # 메모리 · 지주사 · PCB · 전력기기 · 보안 · 신규주도섹터 · ESS(아카이브) · AI네오클라우드
│   ├── 기업분석/                 # 개별 기업 심층 분석 DB & company_db_index.json
│   ├── 인뎁스리포트/             # 증권사 인뎁스 리포트 정리본 & assets/
│   ├── 종합코멘트/               # 일간 CIO · 글로벌 3대 데스크 종합 코멘트
│   ├── 주간복기/                 # 주간 IC 복기 · Red-Team 리포트
│   ├── 플레이북/                 # 이벤트 D-1 If-Then 플레이북 · 어닝팩/
│   └── 피어비교/                 # 섹터별 글로벌·국내 피어 비교표
├── 콘텐츠/                       # 외부 발행·가공 콘텐츠
│   ├── 블로그/                   # 블로그·딥다이브 발행본
│   └── 텍스트정리/               # 강의·방송 .txt 원본 및 -음슴체 정리본
├── 아카이브/                     # 과거 초기 리포트 및 레거시 스크립트
│   └── 202612_초기리포트/        # 12/13~14 초기 리포트, charts/, legacy_scripts/
├── scripts/                     # 자동화 파이프라인 스크립트
│   ├── runners/                 # launchd 진입점 셸 스크립트 (`run_*.sh`, `watch_*.sh`, `lib_common.sh`)
│   ├── launchd/                 # macOS LaunchAgents `.plist` 정본
│   ├── prompts/                 # 에이전트 프롬프트 `.txt` 및 감시 설정 JSON
│   ├── data/                    # 시세·공시·어닝팩·레지스트리·DB 인덱스 수집/생성
│   ├── excel/                   # 섹터·보유종목 엑셀 시뮬레이터 빌드·주가 갱신
│   ├── indepth/                 # 와이즈리포트 인뎁스 감지·PDF 추출·백필·Oracle 동기화
│   ├── media/                   # 차트/공시 캡처 · Notion 변환 · 인쇄 · 검수
│   └── logs/                    # 런타임 로그·스냅샷 캐시·재시도 상태(gitignore)
└── .agents/skills/              # 섹터 손익비 플레이북 스킬 & 참조 가이드
```

## 자동화 스케줄 (`scripts/launchd/`)

| LaunchAgent | 주기 | 실행 스크립트 |
| --- | --- | --- |
| `com.jeongwoo.daily-sector-briefing` | 매일 `05:10` KST | `scripts/runners/run_daily_briefing.sh` |
| `com.jeongwoo.wisereport-indepth-watcher` | 매 `30분` | `scripts/runners/watch_wisereport_indepth.sh` |
| `com.jeongwoo.weekly-ic-review` | 매주 일요일 `09:00` KST | `scripts/runners/run_weekly_review.sh` |
| `com.jeongwoo.network-catchup` | 네트워크 변경 · `5분` · 부팅 시 | `scripts/runners/run_network_catchup.sh` |
| `com.jeongwoo.indepth-backfill-1month` | 부팅 시 1회 | `scripts/indepth/run_indepth_backfill_batch.py` |

## 자주 쓰는 명령어

```sh
# 정량 스냅샷 갱신
python3 scripts/data/fetch_quant_snapshot.py

# 와이즈리포트 신규 인뎁스 감지 (드라이런)
python3 scripts/indepth/detect_wisereport_indepth.py --dry-run

# 기업분석 DB 목차 갱신
python3 scripts/data/build_company_db_index.py

# Oracle 서버(/state/indepth, /state/research_os) 증분 동기화
python3 scripts/indepth/sync_indepth_to_oracle.py
```

상세 운영 절차와 Notion DB ID는 [docs/PIPELINE_RUNBOOK.md](docs/PIPELINE_RUNBOOK.md)를 참고합니다.
