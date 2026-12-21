# TieCheck

**Deterministic workbook sanity auditor, budget-change bridge engine, and 48-case FP&A skill eval harness built from Aleph's open Claude Skills specifications.**

- **Live demo:** [https://roboht.github.io/tiecheck/](https://roboht.github.io/tiecheck/)
- **Source & fixtures:** [https://github.com/RobOHt/tiecheck](https://github.com/RobOHt/tiecheck)

> Independent engineering prototype by Robin Zhong. Not affiliated with Aleph Labs, Inc.

![TieCheck Model Sanity Auditor — desktop live view](docs/uat/01-sanity-broken-desktop.png)

## Why I built this (firsthand findings from Aleph's public surfaces)

On December 21, 2026, I walked Aleph's publicly accessible product surfaces (`app.getaleph.com`, `/trial`, `/apps/fpa-fitness-score`, `/platform/ai/variance-analysis`, `/platform/ai/mcp`, `mcp.getaleph.com`, `github.com/GetAleph/cursor-plugin`, and all nine `.skill` archives in `/claude-skills-library`).

Both `model-sanity-checker.skill` (`v1.0.0`) and `budget-change-digest.skill` (`v1.0.0`) ship thorough finance verification rubrics, yet their own `README.txt` states:

> *"Every file inside is plain-text markdown. There is no executable code in this package."*

That leaves an LLM writing ad-hoc parsing code on every run against specs that explicitly demand **"the same answer 10 out of 10 times"**:

1. **Cached-value drift (`data_only=True` trap):** Generated or unsaved `.xlsx` exports carry `null` or stale cached formula values. Reading cached values alone silently hides broken totals or turns tie checks into `None`.
2. **Positional diffing & rename noise:** Comparing budget versions by row index breaks on inserted or reordered lines, and treating a rename like `Cloud hosting` to `Cloud & infrastructure` (`$424K`) as a removal plus an addition destroys bridge credibility.
3. **Attribution leakage:** Without an enforced attribution gate, a permissive pass treats proximity comments, restatements (*"Increased events budget"*), department-only owners (*"G&A"*), and prior-round excuses as valid reasons, hiding unexplained spend.
4. **Silent rounding plugs & false clean verdicts:** Values-only CSV exports cannot verify formulas or buried hardcodes, yet naive passes mark those categories "Reviewed clean" instead of isolating them under *"What this pass can't see."*

**TieCheck** turns Aleph's prose specifications into deterministic, cell-traceable TypeScript software that runs directly in the browser or Node CLI on real `.xlsx`, `.xlsm`, and `.csv` files—and pairs cleanly with Aleph's hosted MCP server (`https://mcp.getaleph.com/mcp`) via an explicit JSON-RPC tool contract.

## What it does

### 1. Model Sanity Auditor (`model-sanity-checker` v1.0.0)
- **Real `.xlsx` / `.xlsm` / `.csv` parsing + deterministic Excel formula evaluator** (`src/workbook/parser.ts`, `src/workbook/evaluator.ts`) supporting cross-sheet references, ranges, `SUM`, `AVERAGE`, `IF`, `IFERROR`, `SUMIF`, `SUMIFS`, error propagation (`#REF!`, `#DIV/0!`, `#VALUE!`, `#N/A`), and cycle detection with zero `eval()`.
- **All 5 Aleph checklist categories and 20 check IDs** (`src/sanity/auditor.ts`):
  - **Formula integrity:** error values (including hidden rows/cols), R1C1-normalized neighbor pattern breaks, wrong absolute anchors (`$B$4`), off-by-one `SUM` ranges.
  - **Buried hardcodes:** numeric constants inside formula rows, unlabeled magic literals inside formulas, assumption bypasses against labeled `Assumptions` rates.
  - **Ties & totals:** stale cached formula values (`cached !== recomputed`), independent subtotal recomputation, cross-tab summary ties, margin % denominator verification, row-vs-column grid total agreement.
  - **Cross-tab consistency:** duplicated conflicting assumptions, quarter/period header shifts, `$K` vs raw `$` unit outliers, stated assumptions left unused.
  - **Hygiene:** hidden rows carrying live values into visible totals, stale year/version headers, mid-row sign flips, external workbook links (`[Q3_Actuals_Final.xlsx]`).
- **Interactive cell-provenance grid** following Aleph's own `excel-formatting-guidelines.md` standard (blue hardcoded inputs, black same-tab formulas, green cross-tab formulas, parenthesized negative dollars, 1-decimal percents). Toggle between **Recomputed Live**, **Cached (`data_only=True`)**, and **Formula View (`data_only=False`)**, click any finding to jump to its exact cell, download the binary `.xlsx` fixtures to inspect in Excel, or drop your own `.xlsx`/`.csv` file.
- **Values-only CSV guard:** Never issues `✅ Ties clean` or pads `Reviewed clean` on CSV inputs; returns `⚪ Limited pass` and lists unrun categories under *"What this pass can't see."*

### 2. Budget Change Digest (`budget-change-digest` v1.0.0)
- **4-tier identity aligner** (`src/digest/aligner.ts`): matches strictly by identity (1. stable account key -> 2. dept + exact name -> 3. dept + abbreviation-folded name -> 4. dept + close name & comparable value as a **proposed rename candidate requiring human confirmation**, never auto-accepted), isolates zero-delta structural renames from bridge deltas, and enforces Aleph's **>10% restructure circuit breaker**.
- **Exact-tying interactive SVG waterfall bridge** (`src/digest/bridge.ts`): ranks drivers by absolute impact from the key metric's point of view (cost increase = negative to EBITDA), proves `drivers + residual === net movement` to `$0.00` with zero rounding plugs, and enforces the **15% residual auto-lowering guard** live when dragging materiality sliders.
- **Strict attribution gate & cross-round open items** (`src/digest/attribution.ts`): rejects proximity comments, restatements, department-only owners, and prior-round excuses, surfaces every rejected source in an inspectable audit trail, splits partial attributions (`Owner without reason` vs `Unowned` vs `No owner, no reason`), preserves flat departments in the summary table, and carries forward prior open items (`Resolved`, `Still open`, and `Stale — Escalated`).

![TieCheck Budget Change Digest — interactive EBITDA waterfall bridge](docs/uat/02-digest-bridge-desktop.png)

### 3. 48-Case Adversarial Skill Eval Harness & 10× Invariance Proof
- Runs **48 concrete adversarial cases** (24 `model-sanity-checker` + 24 `budget-change-digest`) live in the browser and CLI (`npm run evals`) across three deterministic engine modes:

| Execution Mode | Total (48) | Pass Rate | Model Sanity (24) | Budget Digest (24) |
|---|---:|---:|---:|---:|
| Values-Only / Positional Baseline | 16 / 48 | 33.3% | 2 / 24 | 14 / 24 |
| Permissive Unverified Baseline | 17 / 48 | 35.4% | 3 / 24 | 14 / 24 |
| **TieCheck Deterministic Engine** | **48 / 48** | **100.0%** | **24 / 24** | **24 / 24** |

- **10× Shuffle & Cache-Strip Invariance:** Across 10 seeded shuffles of cell insertion order, budget row order, and attribution record order, TieCheck produces **10/10 byte-identical sanity findings** (`fnv1a:837d8236`) and **10/10 byte-identical exact-tying bridges** (`fnv1a:a7323bd1`, tie error `$0.00`).

![TieCheck 48-Case Eval Harness and 10x Invariance Proof](docs/uat/03-eval-harness-desktop.png)

### 4. MCP Tool Contract (`src/mcp/contract.ts`)
Includes a live JSON-RPC 2.0 simulator in the UI (**MCP Contract** drawer) exposing `tiecheck_audit_workbook`, `tiecheck_diff_budgets`, and `tiecheck_run_evals`, showing how deterministic skill verifiers slot beside Aleph's hosted MCP tools (`evaluate_aleph_function`, `compare_spreadsheet_versions`, `run_checks` on `https://mcp.getaleph.com/mcp`).

## Quick start & testing

```bash
npm install
npm run typecheck   # Strict TypeScript check across src/, tests/, and web/src/
npm test            # 46 Vitest unit, roundtrip, digest, sanity, and 48-case eval tests
npm run evals       # Print 48-case adversarial eval + 10x invariance table in CLI
npm run fixtures    # Regenerate real binary .xlsx/.csv workbooks in fixtures/
npm run dev         # Start local Vite workbench
```

Run the CLI directly on any spreadsheet:

```bash
npx tsx src/cli.ts audit fixtures/SaaS_FY27_Operating_Plan_Broken.xlsx
npx tsx src/cli.ts audit fixtures/SaaS_FY27_Operating_Plan_Clean.xlsx
npx tsx src/cli.ts diff fixtures/FY27_Budget_v3.xlsx fixtures/FY27_Budget_v4.xlsx
```

## Live UAT verification

Every primary flow was tested end-to-end against the live GitHub Pages deployment in a real Chromium browser at desktop (`1440×900`) and mobile (`390×844`) viewports, with screenshots saved under [`docs/uat/`](docs/uat/):

- Broken FY27 workbook audit (`🔴 Don't send yet`), cell highlight jump, Formula/Cached/Recomputed view switching, and real `.xlsx` download (`01-sanity-broken-desktop.png`)
- Clean FY27 workbook re-run dropping findings to `0` (`✅ Ties clean`) and Values-Only CSV `⚪ Limited pass` guard
- Budget v3 → v4 interactive EBITDA waterfall bridge (`$10,050,000 → $9,378,000`, tie error `$0.00`), Tier-4 rename confirmation, materiality slider triggering the 15% residual guard, and rejected pseudo-attribution audit (`02-digest-bridge-desktop.png`)
- Live 48-case adversarial eval execution (`48/48`, `10/10` invariance) and MCP JSON-RPC tool drawer (`03-eval-harness-desktop.png`, `04-mcp-drawer-desktop.png`)
- Mobile `390×844` responsive check with zero horizontal page overflow (`05-mobile-390.png`)

## Honest limits

- **Synthetic FP&A fixtures:** Because `app.getaleph.com`, `docs.getaleph.com`, and `mcp.getaleph.com` require a provisioned customer workspace, the included `.xlsx` and budget datasets are synthetic Series B SaaS plans built to exercise every rule in Aleph's public `.skill` files rather than live ERP exports. Anyone can upload their own `.xlsx` or `.csv` workbooks locally in the browser (no data leaves the client).
- **Formula engine coverage:** The recursive-descent evaluator covers standard FP&A functions (`SUM`, `AVERAGE`, `MIN`, `MAX`, `COUNT`, `COUNTA`, `ABS`, `ROUND`, `IF`, `IFERROR`, `ISERROR`, `SUMIF`, `SUMIFS`, `PRODUCT`, `AND`, `OR`, arithmetic, comparisons, cross-sheet ranges). Volatile or legacy lookup macros (`XLOOKUP`, `INDEX/MATCH`, VBA, `OFFSET`, `INDIRECT`) are outside this prototype's evaluator scope.
- **Deterministic baselines, not live LLM sampling:** The two comparison baselines (`Values-Only / Positional` and `Permissive Unverified`) are deterministic reproductions of the exact failure modes named in Aleph's skill documentation, not stochastic live API calls to an external LLM.
- **Internal consistency only:** As Aleph's own `model-sanity-checker` spec notes, workbook auditing proves internal formula and tie integrity; verifying that numbers match upstream ERP, HRIS, or CRM records requires a governed data connection like Aleph.
