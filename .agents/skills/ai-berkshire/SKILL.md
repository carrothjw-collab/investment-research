---
name: ai-berkshire
description: >-
  AI Berkshire 4-master qualitative value-investing framework (Warren Buffett,
  Charlie Munger, Duan Yongping, Li Lu) from xbtlin/ai-berkshire. Use when the
  user asks for management deep-dives (경영진 심층), supply-chain bottleneck
  hunting (병목 헌터), thesis drift detection (투자 가설 표류 감시), Duan
  Yongping Q&A (단융핑 관점), Buffett pre-buy checklists, industry funnels,
  quality screens, deep company series, earnings reviews, or news-pulse
  attribution. Progressive-disclosure hub routing to 22 vendored investing
  modules.
---

# AI Berkshire — Qualitative Value-Investing Skill Hub

Progressive-disclosure router for `xbtlin/ai-berkshire` (4-master methodology: Buffett · Munger · Duan Yongping · Li Lu). Load **only** the matching module below on demand — never read all 22 modules into context at once.

## Antigravity Runtime Adapter

1. **Progressive Disclosure**: Identify the single module that matches the user's request and read its vendored file at `./vendor/codex-skills/<module>/SKILL.md` (and, if needed, its canonical source at `./vendor/skills/<module>.md`).
2. **Path Resolution**:
   - References to `tools/*.py` or `tools/*.sh` resolve to `./vendor/tools/` (relative to `.agents/skills/ai-berkshire/`).
   - References to `skills/*.md` resolve to `./vendor/skills/`.
   - Treat `$ARGUMENTS` as the user's request in the current conversation.
3. **Tool Mapping** (Claude Code / Codex → Antigravity):
   - `Task` / `Agent` / parallel team roles → `invoke_subagent` (run independent roles in parallel; skip `TeamCreate` / `TaskCreate` / `TaskUpdate` / `TeamDelete` scaffolding).
   - `WebSearch` / `WebFetch` → `search_web`.
   - `Bash` → `run_command`.
   - `Read` / `Write` / `Edit` → `read_file` / `write_file` / `edit_file`.
4. **Workspace Style & Coexistence**:
   - Respond in Korean matching the workspace `AGENTS.md` style (`-음슴체`, concise, verifiable primary-source citations) unless the user requests another language.
   - Do **not** override `sector-risk-reward-playbook` on full end-to-end sector runs; use `ai-berkshire` modules to deepen qualitative lenses (management, bottleneck, thesis drift, master Q&A) or run standalone company/thesis workflows.

## Module Routing Table (22 Active Investing Modules)

> Excluded from active routing: `wechat-article` (WeChat publishing workflow) and `eval-bench` (internal upstream repo benchmark).

### 1. Core Qualitative & 4-Master Research
| Module | Focus | File |
| :--- | :--- | :--- |
| `investment-research` | 4-master full company deep-dive (Buffett · Munger · Duan Yongping · Li Lu) | [SKILL.md](./vendor/codex-skills/investment-research/SKILL.md) |
| `investment-research-lite` | Streamlined 4-master company research | [SKILL.md](./vendor/codex-skills/investment-research-lite/SKILL.md) |
| `investment-team` | 4-role parallel analyst team research | [SKILL.md](./vendor/codex-skills/investment-team/SKILL.md) |
| `deep-company-series` | Multi-part (3–8 essay) deep company breakdown series | [SKILL.md](./vendor/codex-skills/deep-company-series/SKILL.md) |
| `dyp-ask` | Duan Yongping (단융핑) Q&A lens ("10-year owner test") | [SKILL.md](./vendor/codex-skills/dyp-ask/SKILL.md) |
| `private-company-research` | Unlisted / private company multi-agent deep-dive | [SKILL.md](./vendor/codex-skills/private-company-research/SKILL.md) |
| `era-alpha` | Secular-era core asset identification & holding framework | [SKILL.md](./vendor/codex-skills/era-alpha/SKILL.md) |
| `income-investment` | Durable & opportunistic dividend / income investing | [SKILL.md](./vendor/codex-skills/income-investment/SKILL.md) |
| `investment-memo-craft` | Memo writing, narrative flow, and layout overlay | [SKILL.md](./vendor/codex-skills/investment-memo-craft/SKILL.md) |

### 2. Management, Moat & Value-Chain Bottlenecks
| Module | Focus | File |
| :--- | :--- | :--- |
| `management-deep-dive` | Management integrity, capital allocation, Say-Do track record (`경영진 심층`) | [SKILL.md](./vendor/codex-skills/management-deep-dive/SKILL.md) |
| `bottleneck-hunter` | Supply-chain bottleneck & profit-pool hunting (`병목 헌터`) | [SKILL.md](./vendor/codex-skills/bottleneck-hunter/SKILL.md) |
| `industry-research` | Full value-chain industry scan + 4-master stock analysis | [SKILL.md](./vendor/codex-skills/industry-research/SKILL.md) |

### 3. Thesis Discipline, Checklists & Drift Detection
| Module | Focus | File |
| :--- | :--- | :--- |
| `investment-checklist` | Buffett pre-buy qualitative checklist | [SKILL.md](./vendor/codex-skills/investment-checklist/SKILL.md) |
| `thesis-drift` | Detect fact changes vs. narrative rationalization (`투자 가설 표류 감시`) | [SKILL.md](./vendor/codex-skills/thesis-drift/SKILL.md) |
| `thesis-tracker` | Post-buy thesis monitoring discipline | [SKILL.md](./vendor/codex-skills/thesis-tracker/SKILL.md) |

### 4. Screening & Industry Funnel
| Module | Focus | File |
| :--- | :--- | :--- |
| `industry-funnel` | Narrow an entire market/sector down to top 3 candidates | [SKILL.md](./vendor/codex-skills/industry-funnel/SKILL.md) |
| `quality-screen` | 7-rule elimination screen for non-tier-1 companies | [SKILL.md](./vendor/codex-skills/quality-screen/SKILL.md) |

### 5. Earnings, News Pulse, Data & Portfolio Review
| Module | Focus | File |
| :--- | :--- | :--- |
| `earnings-review` | Primary-source earnings report deep read | [SKILL.md](./vendor/codex-skills/earnings-review/SKILL.md) |
| `earnings-team` | 4-master parallel earnings review team | [SKILL.md](./vendor/codex-skills/earnings-team/SKILL.md) |
| `news-pulse` | Rapid 4-angle attribution for sudden stock moves | [SKILL.md](./vendor/codex-skills/news-pulse/SKILL.md) |
| `portfolio-review` | From picking companies to managing a portfolio | [SKILL.md](./vendor/codex-skills/portfolio-review/SKILL.md) |
| `financial-data` | Financial data sourcing & cross-verification rules | [SKILL.md](./vendor/codex-skills/financial-data/SKILL.md) |

## Upstream Provenance
- **Repository**: https://github.com/xbtlin/ai-berkshire
- **Installed Commit**: `00ff207` (sparse checkout: `codex-skills`, `skills`, `tools`, `CLAUDE.md`, `AGENTS.md`, `README_EN.md`, `LICENSE`)
- **Installed Date**: `2026-12-30`
- **Additional Docs**: [README_EN.md](./vendor/README_EN.md) · [AGENTS.md](./vendor/AGENTS.md) · [LICENSE](./vendor/LICENSE)
