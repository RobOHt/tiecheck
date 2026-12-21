import { useMemo, useState } from "react";
import {
  CheckCircle2,
  XCircle,
  RefreshCw,
  ShieldCheck,
  Fingerprint,
  Search,
  ChevronDown,
  ChevronRight,
  BarChart3,
} from "lucide-react";
import type { EvalCaseOutcome, EvalEngineMode, EvalSuiteSummary, EvalTrack } from "@core/types";
import { runAllEvals } from "@core/evals/runner";

const ENGINE_MODES: EvalEngineMode[] = [
  "values_positional",
  "permissive_unverified",
  "tiecheck",
];

const MODE_DESCRIPTIONS: Record<EvalEngineMode, string> = {
  values_positional: "Reads cached values only & aligns budget rows by position",
  permissive_unverified: "Trusts cached formulas & accepts unverified / proximity notes",
  tiecheck: "Recomputes formulas, enforces 4-tier alignment & strict attribution",
};

function formatPct(rate: number): string {
  const pct = rate <= 1 ? rate * 100 : rate;
  return `${pct.toFixed(1)}%`;
}

function getFillClass(rate: number): string {
  const pct = rate <= 1 ? rate * 100 : rate;
  if (pct >= 95) return "fill-clean";
  if (pct >= 60) return "fill-warn";
  return "fill-danger";
}

function isDivergent(outcome: EvalCaseOutcome): boolean {
  const tc = outcome.results.tiecheck.passed;
  const vp = outcome.results.values_positional.passed;
  const pu = outcome.results.permissive_unverified.passed;
  return tc && (!vp || !pu);
}

export function EvalWorkbench() {
  const [summary, setSummary] = useState<EvalSuiteSummary>(() => runAllEvals());
  const [runCount, setRunCount] = useState<number>(1);
  const [trackFilter, setTrackFilter] = useState<"all" | EvalTrack>("all");
  const [statusFilter, setStatusFilter] = useState<"all" | "divergent" | "any_fail">("all");
  const [searchQuery, setSearchQuery] = useState<string>("");
  const [expandedId, setExpandedId] = useState<string | null>(null);

  const handleRerun = () => {
    const next = runAllEvals();
    setSummary(next);
    setRunCount((prev) => prev + 1);
  };

  const divergentCount = useMemo(
    () => summary.outcomes.filter((o) => isDivergent(o)).length,
    [summary.outcomes]
  );

  const filteredOutcomes = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return summary.outcomes.filter((o) => {
      if (trackFilter !== "all" && o.track !== trackFilter) return false;
      if (statusFilter === "divergent" && !isDivergent(o)) return false;
      if (
        statusFilter === "any_fail" &&
        o.results.values_positional.passed &&
        o.results.permissive_unverified.passed &&
        o.results.tiecheck.passed
      ) {
        return false;
      }
      if (q) {
        const hay = `${o.id} ${o.title} ${o.category} ${o.specRule} ${o.track}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [summary.outcomes, trackFilter, statusFilter, searchQuery]);

  const { invariance } = summary;
  const invarianceHealthy =
    invariance.sanityIdenticalRuns === invariance.runs &&
    invariance.digestIdenticalRuns === invariance.runs &&
    invariance.allBridgesTieToZero;

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: "16px" }}>
      {/* Top Toolbar */}
      <div className="workbench-toolbar">
        <div className="card-title-block">
          <div style={{ display: "flex", alignItems: "center", gap: "8px", flexWrap: "wrap" }}>
            <h2 className="card-title" style={{ fontSize: "15px" }}>
              <BarChart3 size={16} />
              48-Case Spec Eval Harness &amp; 10&times; Invariance Suite
            </h2>
            <span className="badge badge-info mono">
              {summary.totalCases} cases &middot; {summary.durationMs.toFixed(1)} ms
            </span>
            <span className="badge badge-neutral mono">Run #{runCount}</span>
          </div>
          <p className="card-subtitle">
            Head-to-head benchmark of TieCheck Deterministic against values-only positional and permissive unverified baselines across Aleph&rsquo;s two FP&amp;A skill specs.
          </p>
        </div>

        <div className="toolbar-actions">
          <button type="button" className="btn btn-primary" onClick={handleRerun}>
            <RefreshCw size={14} />
            Re-run {summary.totalCases || 48} Evals + {invariance.runs}&times; Invariance
          </button>
        </div>
      </div>

      {/* 3-Mode Comparison Cards */}
      <div className="eval-mode-grid">
        {ENGINE_MODES.map((mode) => {
          const stats = summary.byMode[mode];
          const pct = stats.passRate <= 1 ? stats.passRate * 100 : stats.passRate;
          const sanityPct = stats.sanityTotal > 0 ? (stats.sanityPassed / stats.sanityTotal) * 100 : 0;
          const digestPct = stats.digestTotal > 0 ? (stats.digestPassed / stats.digestTotal) * 100 : 0;
          const isTieCheck = mode === "tiecheck";

          return (
            <div
              key={mode}
              className={`eval-mode-card ${isTieCheck ? "mode-tiecheck" : ""}`}
            >
              <div style={{ display: "flex", alignItems: "flex-start", justifyContent: "space-between", gap: "8px" }}>
                <div>
                  <div style={{ fontWeight: 700, fontSize: "14px", color: "var(--ink-primary)" }}>
                    {stats.label}
                  </div>
                  <div style={{ fontSize: "12px", color: "var(--ink-muted)", marginTop: "2px" }}>
                    {MODE_DESCRIPTIONS[mode]}
                  </div>
                </div>
                <span
                  className={`badge mono ${
                    isTieCheck
                      ? "badge-clean"
                      : pct >= 60
                        ? "badge-fragile"
                        : "badge-wrong"
                  }`}
                >
                  {stats.passed}/{summary.totalCases}
                </span>
              </div>

              <div style={{ display: "flex", alignItems: "baseline", justifyContent: "space-between" }}>
                <span
                  className={`kpi-value ${
                    isTieCheck ? "text-clean" : pct < 60 ? "text-wrong" : "text-fragile"
                  }`}
                  style={{ fontSize: "28px" }}
                >
                  {formatPct(stats.passRate)}
                </span>
                <span className="mono" style={{ fontSize: "12px", color: "var(--ink-muted)" }}>
                  {stats.failed} failed
                </span>
              </div>

              <div className="progress-track" aria-label={`${stats.label} pass rate ${pct.toFixed(1)}%`}>
                <div
                  className={`progress-fill ${getFillClass(stats.passRate)}`}
                  style={{ width: `${Math.min(100, Math.max(0, pct))}%` }}
                />
              </div>

              <div className="track-breakdown">
                <div>
                  <div style={{ fontSize: "11px", color: "var(--ink-faint)", fontWeight: 600 }}>
                    model-sanity-checker
                  </div>
                  <div className="mono" style={{ fontWeight: 600, color: "var(--ink-primary)", marginTop: "2px" }}>
                    {stats.sanityPassed}/{stats.sanityTotal}{" "}
                    <span style={{ color: "var(--ink-muted)", fontWeight: 400 }}>
                      ({sanityPct.toFixed(1)}%)
                    </span>
                  </div>
                </div>
                <div>
                  <div style={{ fontSize: "11px", color: "var(--ink-faint)", fontWeight: 600 }}>
                    budget-change-digest
                  </div>
                  <div className="mono" style={{ fontWeight: 600, color: "var(--ink-primary)", marginTop: "2px" }}>
                    {stats.digestPassed}/{stats.digestTotal}{" "}
                    <span style={{ color: "var(--ink-muted)", fontWeight: 400 }}>
                      ({digestPct.toFixed(1)}%)
                    </span>
                  </div>
                </div>
              </div>
            </div>
          );
        })}
      </div>

      {/* Comparative Pass-Rate Bar Chart + 10x Determinism & Invariance Proof */}
      <div className="digest-equal-col">
        {/* Bar Chart Card */}
        <div className="card">
          <div className="card-header">
            <div className="card-title-block">
              <h3 className="card-title">Pass Rate Comparison by Engine &amp; Track</h3>
              <p className="card-subtitle">
                {divergentCount} of {summary.totalCases} cases expose silent failures in at least one baseline engine
              </p>
            </div>
          </div>
          <div className="card-body" style={{ display: "flex", flexDirection: "column", gap: "14px" }}>
            {(
              [
                {
                  label: "Overall Suite",
                  getRate: (m: EvalEngineMode) =>
                    summary.byMode[m].passRate <= 1
                      ? summary.byMode[m].passRate * 100
                      : summary.byMode[m].passRate,
                },
                {
                  label: "Track 1: model-sanity-checker",
                  getRate: (m: EvalEngineMode) =>
                    summary.byMode[m].sanityTotal > 0
                      ? (summary.byMode[m].sanityPassed / summary.byMode[m].sanityTotal) * 100
                      : 0,
                },
                {
                  label: "Track 2: budget-change-digest",
                  getRate: (m: EvalEngineMode) =>
                    summary.byMode[m].digestTotal > 0
                      ? (summary.byMode[m].digestPassed / summary.byMode[m].digestTotal) * 100
                      : 0,
                },
              ] as const
            ).map((group) => (
              <div key={group.label} style={{ display: "flex", flexDirection: "column", gap: "6px" }}>
                <div style={{ fontSize: "12px", fontWeight: 600, color: "var(--ink-secondary)" }}>
                  {group.label}
                </div>
                {ENGINE_MODES.map((mode) => {
                  const pct = group.getRate(mode);
                  return (
                    <div
                      key={mode}
                      style={{
                        display: "grid",
                        gridTemplateColumns: "165px minmax(0, 1fr) 48px",
                        alignItems: "center",
                        gap: "10px",
                      }}
                    >
                      <span style={{ fontSize: "11.5px", color: "var(--ink-muted)", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>
                        {summary.byMode[mode].label}
                      </span>
                      <div className="progress-track">
                        <div
                          className={`progress-fill ${getFillClass(pct / 100)}`}
                          style={{ width: `${Math.min(100, Math.max(0, pct))}%` }}
                        />
                      </div>
                      <span className="mono" style={{ fontSize: "11.5px", textAlign: "right", fontWeight: 600 }}>
                        {pct.toFixed(1)}%
                      </span>
                    </div>
                  );
                })}
              </div>
            ))}
          </div>
        </div>

        {/* 10x Invariance Proof Card */}
        <div className="card">
          <div className="card-header">
            <div className="card-title-block">
              <h3 className="card-title">
                <ShieldCheck size={16} color="var(--status-clean)" />
                {invariance.runs}&times; Determinism &amp; Order-Invariance Proof
              </h3>
              <p className="card-subtitle">
                Verified across shuffled row orders, shuffled sheet orders, and stripped cached values
              </p>
            </div>
            <span className={`badge ${invarianceHealthy ? "badge-clean" : "badge-wrong"}`}>
              {invarianceHealthy ? "Verified 100% Invariant" : "Drift Detected"}
            </span>
          </div>

          <div className="card-body" style={{ display: "flex", flexDirection: "column", gap: "12px" }}>
            <div className="invariance-grid">
              <div className="invariance-stat">
                <span className="kpi-label">Sanity Finding Identity</span>
                <span className="kpi-value text-clean">
                  {invariance.sanityIdenticalRuns}/{invariance.runs}
                </span>
                <span className="kpi-meta">Identical findings under sheet/row shuffle &amp; stripped cache</span>
              </div>

              <div className="invariance-stat">
                <span className="kpi-label">Digest Bridge Identity</span>
                <span className="kpi-value text-clean">
                  {invariance.digestIdenticalRuns}/{invariance.runs}
                </span>
                <span className="kpi-meta">Identical alignment, drivers &amp; unexplained ranking</span>
              </div>

              <div className="invariance-stat">
                <span className="kpi-label">Exact Tie Proof</span>
                <span className={`kpi-value ${invariance.allBridgesTieToZero ? "text-clean" : "text-wrong"}`}>
                  {invariance.allBridgesTieToZero ? "$0.00" : "ERR"}
                </span>
                <span className="kpi-meta">
                  Drivers + Residual = Net Movement across all {invariance.runs} runs
                </span>
              </div>
            </div>

            <div style={{ display: "flex", flexDirection: "column", gap: "8px", paddingTop: "4px" }}>
              <div style={{ display: "flex", flexDirection: "column", gap: "4px" }}>
                <span className="kpi-label" style={{ justifyContent: "flex-start" }}>
                  <Fingerprint size={12} />
                  Sanity Report Fingerprint
                </span>
                <code className="fingerprint-code">
                  {invariance.findingFingerprint || "—"}
                </code>
              </div>

              <div style={{ display: "flex", flexDirection: "column", gap: "4px" }}>
                <span className="kpi-label" style={{ justifyContent: "flex-start" }}>
                  <Fingerprint size={12} />
                  Budget Bridge Fingerprint
                </span>
                <code className="fingerprint-code">
                  {invariance.bridgeFingerprint || "—"}
                </code>
              </div>
            </div>
          </div>
        </div>
      </div>

      {/* Filterable Case Explorer Table */}
      <div className="card">
        <div className="card-header">
          <div className="card-title-block">
            <h3 className="card-title">Eval Case Explorer</h3>
            <p className="card-subtitle">
              Showing {filteredOutcomes.length} of {summary.totalCases} cases &middot; Click any row to inspect expected vs observed outputs
            </p>
          </div>

          <div style={{ display: "flex", alignItems: "center", gap: "8px", flexWrap: "wrap" }}>
            <div className="segmented-control">
              <button
                type="button"
                className={`segmented-btn ${trackFilter === "all" ? "active" : ""}`}
                onClick={() => setTrackFilter("all")}
              >
                All Tracks
              </button>
              <button
                type="button"
                className={`segmented-btn ${trackFilter === "model-sanity-checker" ? "active" : ""}`}
                onClick={() => setTrackFilter("model-sanity-checker")}
              >
                model-sanity-checker
              </button>
              <button
                type="button"
                className={`segmented-btn ${trackFilter === "budget-change-digest" ? "active" : ""}`}
                onClick={() => setTrackFilter("budget-change-digest")}
              >
                budget-change-digest
              </button>
            </div>

            <select
              className="filter-select"
              aria-label="Filter by eval status"
              value={statusFilter}
              onChange={(e) => setStatusFilter(e.target.value as "all" | "divergent" | "any_fail")}
            >
              <option value="all">Status: All ({summary.totalCases})</option>
              <option value="divergent">Divergent from baselines ({divergentCount})</option>
              <option value="any_fail">Any engine failed</option>
            </select>

            <div style={{ position: "relative", display: "inline-flex", alignItems: "center" }}>
              <Search
                size={13}
                style={{ position: "absolute", left: "9px", color: "var(--ink-faint)", pointerEvents: "none" }}
              />
              <input
                type="text"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                placeholder="Search ID or spec rule..."
                className="filter-select"
                style={{ paddingLeft: "28px", minWidth: "185px" }}
              />
            </div>
          </div>
        </div>

        <div className="table-scroll">
          <table className="data-table">
            <thead>
              <tr>
                <th style={{ width: "30px" }} />
                <th>Case ID &amp; Track</th>
                <th>Spec Rule &amp; Test Case</th>
                <th>Values-Only / Positional</th>
                <th>Permissive Unverified</th>
                <th>TieCheck Deterministic</th>
              </tr>
            </thead>
            <tbody>
              {filteredOutcomes.length === 0 ? (
                <tr>
                  <td colSpan={6} style={{ textAlign: "center", padding: "28px", color: "var(--ink-muted)" }}>
                    No eval cases match the active filters.
                  </td>
                </tr>
              ) : (
                filteredOutcomes.map((outcome) => {
                  const expanded = expandedId === outcome.id;
                  return (
                    <EvalCaseRow
                      key={outcome.id}
                      outcome={outcome}
                      expanded={expanded}
                      onToggle={() => setExpandedId(expanded ? null : outcome.id)}
                    />
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

interface EvalCaseRowProps {
  outcome: EvalCaseOutcome;
  expanded: boolean;
  onToggle: () => void;
}

function EvalCaseRow({ outcome, expanded, onToggle }: EvalCaseRowProps) {
  const divergent = isDivergent(outcome);

  return (
    <>
      <tr
        onClick={onToggle}
        className={expanded ? "row-selected" : ""}
        style={{ cursor: "pointer" }}
      >
        <td style={{ color: "var(--ink-faint)", paddingRight: "4px" }}>
          {expanded ? <ChevronDown size={14} /> : <ChevronRight size={14} />}
        </td>
        <td>
          <div style={{ display: "flex", alignItems: "center", gap: "6px", flexWrap: "wrap" }}>
            <span className="mono" style={{ fontWeight: 700, color: "var(--ink-primary)" }}>
              {outcome.id}
            </span>
            {divergent && (
              <span className="badge badge-info" style={{ fontSize: "10px", padding: "1px 6px" }}>
                Differentiator
              </span>
            )}
          </div>
          <div style={{ fontSize: "11px", color: "var(--ink-faint)", marginTop: "3px" }}>
            {outcome.track} &middot; {outcome.category}
          </div>
        </td>
        <td style={{ maxWidth: "340px" }}>
          <div style={{ fontWeight: 600, color: "var(--ink-primary)" }}>{outcome.title}</div>
          <div style={{ fontSize: "11.5px", color: "var(--ink-muted)", marginTop: "2px" }}>
            {outcome.specRule}
          </div>
        </td>
        {ENGINE_MODES.map((mode) => {
          const res = outcome.results[mode];
          return (
            <td key={mode} style={{ minWidth: "145px" }}>
              <span className={`eval-status-pill ${res.passed ? "pass" : "fail"}`}>
                {res.passed ? <CheckCircle2 size={11} /> : <XCircle size={11} />}
                {res.passed ? "PASS" : "FAIL"}
              </span>
              <div
                className="mono"
                style={{
                  fontSize: "11px",
                  color: res.passed ? "var(--ink-muted)" : "var(--sev-wrong)",
                  marginTop: "4px",
                  maxWidth: "200px",
                  overflow: "hidden",
                  textOverflow: "ellipsis",
                  whiteSpace: "nowrap",
                }}
                title={res.observed}
              >
                {res.observed}
              </div>
            </td>
          );
        })}
      </tr>

      {expanded && (
        <tr style={{ background: "var(--bg-muted)" }}>
          <td colSpan={6} style={{ padding: "12px 16px" }}>
            <div style={{ display: "flex", flexDirection: "column", gap: "10px" }}>
              <div style={{ fontSize: "12px" }}>
                <strong style={{ color: "var(--ink-primary)" }}>Expected Contract: </strong>
                <span className="mono" style={{ color: "var(--ink-secondary)" }}>
                  {outcome.results.tiecheck.expected}
                </span>
              </div>
              <div className="eval-mode-grid" style={{ gap: "10px" }}>
                {ENGINE_MODES.map((mode) => {
                  const res = outcome.results[mode];
                  return (
                    <div
                      key={mode}
                      style={{
                        background: "#ffffff",
                        border: "1px solid var(--border-hairline)",
                        borderRadius: "8px",
                        padding: "9px 11px",
                      }}
                    >
                      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: "5px" }}>
                        <span style={{ fontSize: "11.5px", fontWeight: 600, color: "var(--ink-primary)" }}>
                          {mode === "values_positional"
                            ? "Values-Only / Positional"
                            : mode === "permissive_unverified"
                              ? "Permissive Unverified"
                              : "TieCheck Deterministic"}
                        </span>
                        <span className={`eval-status-pill ${res.passed ? "pass" : "fail"}`}>
                          {res.passed ? "PASS" : "FAIL"}
                        </span>
                      </div>
                      <div className="mono" style={{ fontSize: "11.5px", color: "var(--ink-secondary)", wordBreak: "break-word" }}>
                        {res.observed}
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          </td>
        </tr>
      )}
    </>
  );
}
