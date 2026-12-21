import { useCallback, useMemo, useState } from "react";
import type { ChangeEvent } from "react";
import {
  AlertTriangle,
  ArrowDownRight,
  ArrowRight,
  ArrowUpRight,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  Copy,
  GitCompareArrows,
  Minus,
  OctagonAlert,
  RotateCcw,
  ShieldAlert,
  ShieldCheck,
  SlidersHorizontal,
  Upload,
} from "lucide-react";
import type {
  AlignedLinePair,
  AttributionStatus,
  BridgeDriver,
  BudgetDigestInput,
  RejectedAttribution,
} from "@core/types";
import { parseBudgetFile } from "@core/workbook/parser";
import { buildBudgetChangeDigest } from "@core/digest/digest";
import { DIGEST_FIXTURE_PRESETS } from "@core/digest/fixtures";

function formatDollars(amount: number, decimals = 0): string {
  const abs = Math.abs(amount);
  const formatted = abs.toLocaleString("en-US", {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });
  if (amount < -1e-9) return `$(${formatted})`;
  return `$${formatted}`;
}

function formatSignedDollars(amount: number, decimals = 0): string {
  if (Math.abs(amount) < 1e-9) return "$0";
  if (amount < 0) return formatDollars(amount, decimals);
  return `+${formatDollars(amount, decimals)}`;
}

function formatCompactDollars(amount: number): string {
  const abs = Math.abs(amount);
  let body: string;
  if (abs >= 1_000_000) {
    body = `${(abs / 1_000_000).toFixed(2)}M`;
  } else if (abs >= 1_000) {
    body = `${Math.round(abs / 1_000).toLocaleString("en-US")}K`;
  } else {
    body = Math.round(abs).toLocaleString("en-US");
  }
  if (amount < -1e-9) return `$(${body})`;
  return `$${body}`;
}

function formatPctOneDecimal(ratio: number | null): string {
  if (ratio === null || !Number.isFinite(ratio)) return "—";
  return `${(ratio * 100).toFixed(1)}%`;
}

function attributionBadgeMeta(status: AttributionStatus): { label: string; className: string } {
  switch (status) {
    case "attributed":
      return { label: "Attributed", className: "badge-clean" };
    case "owner_without_reason":
      return { label: "Owner without reason", className: "badge-fragile" };
    case "unowned":
      return { label: "Unowned", className: "badge-fragile" };
    case "unexplained":
      return { label: "No owner, no reason", className: "badge-wrong" };
  }
}

function rejectionCodeLabel(code: RejectedAttribution["rejectionCode"]): string {
  switch (code) {
    case "proximity_only":
      return "Proximity Note Only";
    case "restatement":
      return "Restatement (Not a Cause)";
    case "department_not_person":
      return "Department Owner (Not Person)";
    case "prior_round_carryover":
      return "Prior-Round Carryover";
    case "missing_reason":
      return "Missing Causal Reason";
    case "missing_owner":
      return "Missing Named Owner";
  }
}

function tierLabel(tier: AlignedLinePair["tier"]): string {
  switch (tier) {
    case "tier1_stable_key":
      return "Tier 1 · Stable ID";
    case "tier2_exact_name":
      return "Tier 2 · Exact Name";
    case "tier3_normalized_name":
      return "Tier 3 · Normalized";
    case "tier4_proposed_rename":
      return "Tier 4 · Proposed Rename";
    case "added":
      return "Added Line";
    case "removed":
      return "Removed Line";
  }
}

function getRenameKeys(pair: AlignedLinePair): { keyA: string; keyB: string } | null {
  if (!pair.lineA || !pair.lineB) return null;
  const keyA = pair.lineA.id ?? `${pair.department}::${pair.lineA.name}`;
  const keyB = pair.lineB.id ?? `${pair.department}::${pair.lineB.name}`;
  return { keyA, keyB };
}

async function copyTextToClipboard(text: string): Promise<boolean> {
  try {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      await navigator.clipboard.writeText(text);
      return true;
    }
  } catch {
    // fallback below
  }
  try {
    const el = document.createElement("textarea");
    el.value = text;
    el.setAttribute("readonly", "");
    el.style.position = "fixed";
    el.style.opacity = "0";
    document.body.appendChild(el);
    el.select();
    const ok = document.execCommand("copy");
    document.body.removeChild(el);
    return ok;
  } catch {
    return false;
  }
}

interface WaterfallBarItem {
  id: string;
  label: string;
  subLabel?: string;
  start: number;
  end: number;
  delta: number;
  kind: "anchor" | "favorable" | "adverse" | "residual";
  unexplained: boolean;
  driver?: BridgeDriver;
}

export function DigestWorkbench() {
  const [activePresetId, setActivePresetId] = useState<string>(
    () => DIGEST_FIXTURE_PRESETS[0]?.id ?? "v3-v4"
  );
  const [baseInput, setBaseInput] = useState<BudgetDigestInput>(() =>
    DIGEST_FIXTURE_PRESETS[0].build()
  );

  // Interactive materiality overrides (percentage values: 10 => 0.10, 0.5 => 0.005)
  const [relPct, setRelPct] = useState<number>(
    () => Math.round(((DIGEST_FIXTURE_PRESETS[0].build().relativeMateriality ?? 0.1) * 100) * 10) / 10
  );
  const [absPct, setAbsPct] = useState<number>(
    () =>
      Math.round(((DIGEST_FIXTURE_PRESETS[0].build().absoluteMaterialityRatio ?? 0.005) * 100) * 10) /
      10
  );
  const [confirmedRenames, setConfirmedRenames] = useState<Record<string, string>>({});
  const [selectedDriverId, setSelectedDriverId] = useState<string | null>(null);
  const [zoomWaterfall, setZoomWaterfall] = useState<boolean>(true);
  const [showRejectedAudit, setShowRejectedAudit] = useState<boolean>(true);
  const [copiedMarkdown, setCopiedMarkdown] = useState<boolean>(false);
  const [uploadError, setUploadError] = useState<string | null>(null);
  const [customFileNames, setCustomFileNames] = useState<{ a?: string; b?: string }>({});

  // Baseline unconfirmed report to preserve visibility of Tier-4 proposals even after checking them
  const baseUnconfirmedReport = useMemo(
    () =>
      buildBudgetChangeDigest({
        ...baseInput,
        relativeMateriality: relPct / 100,
        absoluteMaterialityRatio: absPct / 100,
        confirmedRenames: {},
      }),
    [baseInput, relPct, absPct]
  );

  const report = useMemo(
    () =>
      buildBudgetChangeDigest({
        ...baseInput,
        relativeMateriality: relPct / 100,
        absoluteMaterialityRatio: absPct / 100,
        confirmedRenames,
      }),
    [baseInput, relPct, absPct, confirmedRenames]
  );

  const selectPreset = useCallback((presetId: string) => {
    const preset = DIGEST_FIXTURE_PRESETS.find((p) => p.id === presetId);
    if (!preset) return;
    const built = preset.build();
    setActivePresetId(preset.id);
    setBaseInput(built);
    setRelPct(Math.round(((built.relativeMateriality ?? 0.1) * 100) * 10) / 10);
    setAbsPct(Math.round(((built.absoluteMaterialityRatio ?? 0.005) * 100) * 10) / 10);
    setConfirmedRenames({});
    setSelectedDriverId(null);
    setCustomFileNames({});
    setUploadError(null);
  }, []);

  const handleUploadVersion = useCallback(
    async (slot: "A" | "B", e: ChangeEvent<HTMLInputElement>) => {
      const file = e.target.files?.[0];
      e.target.value = "";
      if (!file) return;
      setUploadError(null);
      try {
        const buffer = await file.arrayBuffer();
        const parsedVersion = parseBudgetFile(
          buffer,
          file.name,
          slot === "A" ? "Uploaded vA" : "Uploaded vB"
        );
        setActivePresetId("uploaded");
        setBaseInput((prev) => ({
          ...prev,
          versionA: slot === "A" ? parsedVersion : prev.versionA,
          versionB: slot === "B" ? parsedVersion : prev.versionB,
        }));
        setCustomFileNames((prev) =>
          slot === "A" ? { ...prev, a: file.name } : { ...prev, b: file.name }
        );
        setConfirmedRenames({});
        setSelectedDriverId(null);
      } catch (err) {
        setUploadError(
          err instanceof Error ? err.message : `Failed to parse budget version ${slot} file.`
        );
      }
    },
    []
  );

  const toggleProposedRename = useCallback((pair: AlignedLinePair) => {
    const keys = getRenameKeys(pair);
    if (!keys) return;
    setConfirmedRenames((prev) => {
      const next = { ...prev };
      if (next[keys.keyA] === keys.keyB) {
        delete next[keys.keyA];
      } else {
        next[keys.keyA] = keys.keyB;
      }
      return next;
    });
  }, []);

  const handleCopyMarkdown = async () => {
    const ok = await copyTextToClipboard(report.markdown);
    if (ok) {
      setCopiedMarkdown(true);
      window.setTimeout(() => setCopiedMarkdown(false), 2000);
    }
  };

  // All rejected pseudo-attributions collected across drivers
  const allRejectedRecords = useMemo(() => {
    const items: Array<{ driver: BridgeDriver; rejection: RejectedAttribution }> = [];
    for (const d of report.materialDrivers) {
      for (const r of d.rejectedSources) {
        items.push({ driver: d, rejection: r });
      }
    }
    return items;
  }, [report.materialDrivers]);

  const attributedDrivers = useMemo(
    () => report.materialDrivers.filter((d) => d.attributionStatus === "attributed"),
    [report.materialDrivers]
  );

  const selectedDriver: BridgeDriver | undefined = useMemo(() => {
    if (selectedDriverId) {
      return report.materialDrivers.find((d) => d.pairId === selectedDriverId);
    }
    return report.materialDrivers[0];
  }, [selectedDriverId, report.materialDrivers]);

  // Build waterfall chart series
  const waterfallBars = useMemo<WaterfallBarItem[]>(() => {
    const bars: WaterfallBarItem[] = [];
    bars.push({
      id: "__start",
      label: report.versionAName,
      subLabel: report.keyMetric,
      start: 0,
      end: report.metricA,
      delta: report.metricA,
      kind: "anchor",
      unexplained: false,
    });

    let running = report.metricA;
    for (const d of report.materialDrivers) {
      const next = running + d.metricImpact;
      bars.push({
        id: d.pairId,
        label: d.lineName,
        subLabel: d.department,
        start: running,
        end: next,
        delta: d.metricImpact,
        kind: d.metricImpact >= 0 ? "favorable" : "adverse",
        unexplained: d.attributionStatus !== "attributed",
        driver: d,
      });
      running = next;
    }

    if (report.residualCount > 0 || Math.abs(report.residualImpact) > 0.01) {
      const next = running + report.residualImpact;
      bars.push({
        id: "__residual",
        label: "Other movement",
        subLabel: `${report.residualCount} line${report.residualCount === 1 ? "" : "s"}`,
        start: running,
        end: next,
        delta: report.residualImpact,
        kind: "residual",
        unexplained: false,
      });
      running = next;
    }

    bars.push({
      id: "__end",
      label: report.versionBName,
      subLabel: report.keyMetric,
      start: 0,
      end: report.metricB,
      delta: report.metricB,
      kind: "anchor",
      unexplained: false,
    });

    return bars;
  }, [report]);

  // Combine currently proposed + previously proposed (now confirmed) renames for interactive toggle UI
  const reviewableProposedRenames = useMemo(() => {
    const byId = new Map<string, AlignedLinePair>();
    for (const p of baseUnconfirmedReport.proposedRenames) {
      byId.set(p.pairId, p);
    }
    for (const p of report.proposedRenames) {
      byId.set(p.pairId, p);
    }
    return Array.from(byId.values());
  }, [baseUnconfirmedReport.proposedRenames, report.proposedRenames]);

  const absNetMove = Math.abs(report.netMovement);
  const defaultRel =
    Math.round(((baseInput.relativeMateriality ?? 0.1) * 100) * 10) / 10;
  const defaultAbs =
    Math.round(((baseInput.absoluteMaterialityRatio ?? 0.005) * 100) * 10) / 10;
  const thresholdsModified = Math.abs(relPct - defaultRel) > 0.01 || Math.abs(absPct - defaultAbs) > 0.01;

  return (
    <div style={{ display: "flex", flexDirection: "column", gap: "16px" }}>
      {/* Top Toolbar */}
      <div className="workbench-toolbar">
        <div className="preset-group">
          <span className="preset-label">Scenarios</span>
          {DIGEST_FIXTURE_PRESETS.map((preset) => (
            <button
              key={preset.id}
              type="button"
              className={`preset-pill ${activePresetId === preset.id ? "active" : ""}`}
              onClick={() => selectPreset(preset.id)}
              title={preset.description}
            >
              {preset.label}
            </button>
          ))}
          {activePresetId === "uploaded" && (
            <span className="badge badge-info mono">
              Custom ({customFileNames.a ?? report.versionAName} &rarr;{" "}
              {customFileNames.b ?? report.versionBName})
            </span>
          )}
        </div>

        <div className="toolbar-actions">
          <label className="file-upload-label" title="Upload Budget Version A (.xlsx or .csv)">
            <Upload size={14} />
            Upload vA
            <input
              type="file"
              accept=".xlsx,.xlsm,.csv"
              onChange={(e) => void handleUploadVersion("A", e)}
            />
          </label>
          <label className="file-upload-label" title="Upload Budget Version B (.xlsx or .csv)">
            <Upload size={14} />
            Upload vB
            <input
              type="file"
              accept=".xlsx,.xlsm,.csv"
              onChange={(e) => void handleUploadVersion("B", e)}
            />
          </label>
          <button
            type="button"
            className="btn btn-primary"
            onClick={() => void handleCopyMarkdown()}
          >
            {copiedMarkdown ? <Check size={14} /> : <Copy size={14} />}
            {copiedMarkdown ? "Copied!" : "Copy Aleph Markdown"}
          </button>
        </div>
      </div>

      {uploadError && (
        <div className="alert-banner alert-danger" role="alert">
          <OctagonAlert size={18} style={{ flexShrink: 0 }} />
          <div>
            <div className="alert-title">Budget File Upload Error</div>
            <div>{uploadError}</div>
          </div>
        </div>
      )}

      {/* Interactive Materiality Controls */}
      <div className="materiality-bar">
        <div className="slider-control">
          <div className="slider-header">
            <span style={{ display: "inline-flex", alignItems: "center", gap: "6px" }}>
              <SlidersHorizontal size={13} color="var(--ink-faint)" />
              Relative Materiality Threshold
            </span>
            <span className="mono" style={{ fontWeight: 700, color: "var(--ink-primary)" }}>
              {relPct.toFixed(1)}%
              {report.residualGuardTriggered && (
                <span style={{ color: "var(--sev-fragile)", fontWeight: 600 }}>
                  {" "}
                  &rarr; eff. {(report.effectiveRelativeThreshold * 100).toFixed(1)}%
                </span>
              )}
            </span>
          </div>
          <input
            type="range"
            min={2}
            max={25}
            step={0.5}
            value={relPct}
            aria-label="Relative materiality threshold percent"
            onChange={(e) => setRelPct(Number.parseFloat(e.target.value))}
          />
        </div>

        <div className="slider-control">
          <div className="slider-header">
            <span>Absolute Threshold (% of Budget)</span>
            <span className="mono" style={{ fontWeight: 700, color: "var(--ink-primary)" }}>
              {absPct.toFixed(1)}% ({formatDollars(Math.round(report.effectiveAbsoluteThreshold))})
              {report.residualGuardTriggered && (
                <span style={{ color: "var(--sev-fragile)", fontWeight: 600 }}>
                  {" "}
                  [auto-lowered]
                </span>
              )}
            </span>
          </div>
          <input
            type="range"
            min={0.1}
            max={2.0}
            step={0.1}
            value={absPct}
            aria-label="Absolute materiality percent of budget"
            onChange={(e) => setAbsPct(Number.parseFloat(e.target.value))}
          />
        </div>

        <div style={{ display: "flex", flexDirection: "column", gap: "6px", alignItems: "flex-start" }}>
          <div style={{ display: "flex", alignItems: "center", gap: "6px", flexWrap: "wrap" }}>
            {report.residualGuardTriggered ? (
              <span className="badge badge-fragile">
                <AlertTriangle size={12} />
                15% Residual Guard Triggered
              </span>
            ) : (
              <span className="badge badge-clean">
                <ShieldCheck size={12} />
                Residual Within 15% Cap ({(report.residualShare * 100).toFixed(1)}%)
              </span>
            )}
            {thresholdsModified && (
              <button
                type="button"
                className="btn btn-sm"
                onClick={() => {
                  setRelPct(defaultRel);
                  setAbsPct(defaultAbs);
                }}
              >
                <RotateCcw size={12} />
                Reset
              </button>
            )}
          </div>
          <span style={{ fontSize: "11.5px", color: "var(--ink-muted)" }}>
            {report.residualGuardTriggered
              ? "Residual exceeded 15% of net movement — thresholds auto-lowered per Aleph spec."
              : "Drag sliders above to test Aleph's 15% residual auto-lowering guard live."}
          </span>
        </div>
      </div>

      {/* Restructure Stop Circuit Breaker Banner */}
      {report.alignment.restructureStop && (
        <div className="alert-banner alert-danger" role="alert">
          <OctagonAlert size={20} style={{ flexShrink: 0, marginTop: "1px" }} />
          <div>
            <div className="alert-title">
              <span>Restructure Circuit Breaker Triggered (&gt;10% Unmatched Lines)</span>
              <span className="badge badge-wrong mono">
                {(report.alignment.unmatchedRate * 100).toFixed(1)}% unmatched ({report.alignment.unmatchedCount} of{" "}
                {report.alignment.totalUniqueCount})
              </span>
            </div>
            <div>
              {report.alignment.restructureReason ??
                "More than 10% of budget lines failed 4-tier alignment. Diffing across a structural reorganization produces misleading noise instead of a causal bridge."}
            </div>
          </div>
        </div>
      )}

      {/* No Attribution Source Warning */}
      {!report.alignment.restructureStop && report.noAttributionSourceSupplied && (
        <div className="alert-banner alert-warning">
          <AlertTriangle size={18} style={{ flexShrink: 0, marginTop: "1px" }} />
          <div>
            <div className="alert-title">No Attribution Source Supplied</div>
            <div>
              Zero change-log entries, cell comments, or email/Slack records were provided for this round. Per Aleph&rsquo;s strict attribution rule, TieCheck never invents explanations — every material driver is routed to the Unexplained List.
            </div>
          </div>
        </div>
      )}

      {/* Headline & KPI Strip */}
      <div className="kpi-grid">
        <div className="kpi-card">
          <div className="kpi-label">
            <span>
              {report.keyMetric} ({report.versionAName} &rarr; {report.versionBName})
            </span>
          </div>
          <div
            className={`kpi-value ${report.netMovement >= 0 ? "text-clean" : "text-wrong"}`}
          >
            {formatSignedDollars(report.netMovement)}
          </div>
          <div className="kpi-meta mono">
            {formatDollars(report.metricA)} &rarr; {formatDollars(report.metricB)}
          </div>
        </div>

        <div className="kpi-card">
          <div className="kpi-label">
            <span>Margin Impact</span>
          </div>
          <div
            className={`kpi-value ${
              report.marginDeltaPts === null
                ? ""
                : report.marginDeltaPts >= 0
                  ? "text-clean"
                  : "text-wrong"
            }`}
          >
            {report.marginDeltaPts === null
              ? "—"
              : `${report.marginDeltaPts >= 0 ? "+" : ""}${report.marginDeltaPts.toFixed(1)} pts`}
          </div>
          <div className="kpi-meta mono">
            {report.marginA !== null && report.marginB !== null
              ? `${formatPctOneDecimal(report.marginA)} → ${formatPctOneDecimal(report.marginB)}`
              : "Revenue margin N/A"}
          </div>
        </div>

        <div className="kpi-card">
          <div className="kpi-label">
            <span>Exact Tie Proof</span>
            <ShieldCheck
              size={14}
              color={report.bridgeTiesExactly ? "var(--status-clean)" : "var(--sev-wrong)"}
            />
          </div>
          <div style={{ marginTop: "2px" }}>
            <span className={`badge ${report.bridgeTiesExactly ? "badge-clean" : "badge-wrong"} mono`}>
              {report.bridgeTiesExactly
                ? `Ties Exact · Error ${formatDollars(report.bridgeTieError, 2)}`
                : `Tie Error ${formatDollars(report.bridgeTieError, 2)}`}
            </span>
          </div>
          <div className="kpi-meta" style={{ marginTop: "4px" }}>
            Drivers + Residual = Net Movement &middot; Top 3 ={" "}
            <span className="mono">{(report.topThreeShareOfNet * 100).toFixed(1)}%</span>
          </div>
        </div>

        <div className="kpi-card">
          <div className="kpi-label">
            <span>Unexplained Exposure</span>
            <ShieldAlert
              size={14}
              color={report.unexplainedList.length > 0 ? "var(--sev-fragile)" : "var(--status-clean)"}
            />
          </div>
          <div
            className={`kpi-value ${
              report.unexplainedList.length > 0 ? "text-fragile" : "text-clean"
            }`}
          >
            {formatDollars(report.unexplainedTotalAbs)}
          </div>
          <div className="kpi-meta">
            <span className="mono">{report.unexplainedList.length}</span> line
            {report.unexplainedList.length === 1 ? "" : "s"} &middot;{" "}
            <span className="mono">{(report.unexplainedShareOfNet * 100).toFixed(1)}%</span> of net move
          </div>
        </div>
      </div>

      {/* 4-Tier Alignment Summary Strip */}
      <div className="alignment-strip">
        <div className="alignment-pills">
          <span style={{ fontWeight: 700, color: "var(--ink-primary)", display: "inline-flex", alignItems: "center", gap: "6px" }}>
            <GitCompareArrows size={15} color="var(--accent-brand)" />
            4-Tier Alignment:
          </span>
          <span className="badge badge-info mono">
            Aligned {report.alignment.alignedCount} of {report.alignment.totalUniqueCount}
          </span>
          <span className="badge badge-neutral mono">
            Renamed: {report.alignment.renamedCount}
          </span>
          <span
            className={`badge mono ${
              report.alignment.proposedRenameCount > 0 ? "badge-fragile" : "badge-neutral"
            }`}
          >
            Proposed: {report.alignment.proposedRenameCount}
          </span>
          <span className="badge badge-neutral mono">Added: {report.alignment.addedCount}</span>
          <span className="badge badge-neutral mono">Removed: {report.alignment.removedCount}</span>
        </div>
        <span style={{ fontSize: "11.5px", color: "var(--ink-muted)" }}>
          <strong>Sign convention:</strong> {report.signConvention}
        </span>
      </div>

      {/* Proposed Rename Confirmation & Structural Renames */}
      {(reviewableProposedRenames.length > 0 || report.structuralRenames.length > 0) && (
        <div className="digest-equal-col">
          {reviewableProposedRenames.length > 0 && (
            <div className="card">
              <div className="card-header">
                <div className="card-title-block">
                  <h3 className="card-title">
                    <AlertTriangle size={15} color="var(--sev-fragile)" />
                    Tier-4 Proposed Renames (Confirmation Required)
                  </h3>
                  <p className="card-subtitle">
                    Toggle confirmation to re-align live and update the bridge &amp; unmatched rate
                  </p>
                </div>
                <span className="badge badge-fragile mono">
                  {report.proposedRenames.length} pending
                </span>
              </div>
              <div className="card-body" style={{ display: "flex", flexDirection: "column", gap: "8px" }}>
                {reviewableProposedRenames.map((pair) => {
                  const keys = getRenameKeys(pair);
                  const isConfirmed = keys ? confirmedRenames[keys.keyA] === keys.keyB : false;
                  return (
                    <div key={pair.pairId} className="rename-row">
                      <div style={{ display: "flex", flexDirection: "column", gap: "3px" }}>
                        <div style={{ display: "flex", alignItems: "center", gap: "6px", flexWrap: "wrap", fontSize: "12.5px" }}>
                          <span className="badge badge-neutral">{pair.department}</span>
                          <span style={{ fontWeight: 600 }}>{pair.lineA?.name ?? "—"}</span>
                          <ArrowRight size={13} color="var(--ink-faint)" />
                          <span style={{ fontWeight: 600, color: "var(--accent-brand)" }}>
                            {pair.lineB?.name ?? "—"}
                          </span>
                        </div>
                        <div className="mono" style={{ fontSize: "11.5px", color: "var(--ink-muted)" }}>
                          {formatDollars(pair.amountA)} &rarr; {formatDollars(pair.amountB)} (impact{" "}
                          {formatSignedDollars(pair.metricImpact)})
                        </div>
                        {pair.note && (
                          <div style={{ fontSize: "11.5px", color: "var(--ink-faint)" }}>{pair.note}</div>
                        )}
                      </div>
                      <label
                        className="toggle-checkbox"
                        style={{
                          padding: "5px 9px",
                          borderRadius: "6px",
                          border: `1px solid ${isConfirmed ? "var(--status-clean-border)" : "var(--border-strong)"}`,
                          background: isConfirmed ? "var(--status-clean-bg)" : "#ffffff",
                          whiteSpace: "nowrap",
                        }}
                      >
                        <input
                          type="checkbox"
                          checked={isConfirmed}
                          onChange={() => toggleProposedRename(pair)}
                        />
                        <span style={{ fontWeight: 600, fontSize: "12px" }}>
                          {isConfirmed ? "Confirmed" : "Confirm Rename"}
                        </span>
                      </label>
                    </div>
                  );
                })}
              </div>
            </div>
          )}

          {report.structuralRenames.length > 0 && (
            <div className="card">
              <div className="card-header">
                <div className="card-title-block">
                  <h3 className="card-title">
                    <CheckCircle2 size={15} color="var(--status-clean)" />
                    Confirmed Structural Renames (Isolated from Bridge)
                  </h3>
                  <p className="card-subtitle">
                    Zero-dollar name/label changes separated so they never create fake add/remove churn
                  </p>
                </div>
                <span className="badge badge-clean mono">
                  {report.structuralRenames.length} isolated
                </span>
              </div>
              <div className="card-body" style={{ display: "flex", flexDirection: "column", gap: "8px" }}>
                {report.structuralRenames.map((pair) => (
                  <div key={pair.pairId} className="rename-row">
                    <div style={{ display: "flex", flexDirection: "column", gap: "3px" }}>
                      <div style={{ display: "flex", alignItems: "center", gap: "6px", flexWrap: "wrap", fontSize: "12.5px" }}>
                        <span className="badge badge-neutral">{pair.department}</span>
                        <span>{pair.lineA?.name ?? "—"}</span>
                        <ArrowRight size={13} color="var(--ink-faint)" />
                        <span style={{ fontWeight: 600 }}>{pair.lineB?.name ?? "—"}</span>
                      </div>
                      <div className="mono" style={{ fontSize: "11.5px", color: "var(--ink-muted)" }}>
                        {tierLabel(pair.tier)} &middot; {formatDollars(pair.amountA)} unchanged ($0 delta)
                      </div>
                    </div>
                    <span className="badge badge-clean mono">$0</span>
                  </div>
                ))}
              </div>
            </div>
          )}
        </div>
      )}

      {/* Interactive SVG Waterfall Bridge + Driver Inspector */}
      {!report.alignment.restructureStop && (
        <div className="digest-two-col">
          <div className="card">
            <div className="card-header">
              <div className="card-title-block">
                <h3 className="card-title">
                  {report.keyMetric} Waterfall Bridge ({report.versionAName} &rarr; {report.versionBName})
                </h3>
                <p className="card-subtitle">
                  Click any bar to inspect line alignment, attribution source, or rejection rationale
                </p>
              </div>
              <div style={{ display: "flex", alignItems: "center", gap: "12px", flexWrap: "wrap" }}>
                <div className="segmented-control" aria-label="Waterfall scale mode">
                  <button
                    type="button"
                    className={`segmented-btn ${zoomWaterfall ? "active" : ""}`}
                    onClick={() => setZoomWaterfall(true)}
                  >
                    Zoom Bridge
                  </button>
                  <button
                    type="button"
                    className={`segmented-btn ${!zoomWaterfall ? "active" : ""}`}
                    onClick={() => setZoomWaterfall(false)}
                  >
                    Zero Baseline
                  </button>
                </div>
                <div className="legend-items" style={{ fontSize: "11px" }}>
                  <span className="legend-item">
                    <span className="legend-swatch" style={{ background: "#15803d" }} />
                    Favorable
                  </span>
                  <span className="legend-item">
                    <span className="legend-swatch" style={{ background: "#b91c1c" }} />
                    Adverse
                  </span>
                  <span className="legend-item">
                    <span
                      className="legend-swatch"
                      style={{
                        background: "transparent",
                        border: "1.5px dashed #b45309",
                      }}
                    />
                    &#9888; Unexplained
                  </span>
                </div>
              </div>
            </div>

            <div className="card-body">
              <WaterfallBridgeSvg
                bars={waterfallBars}
                selectedId={selectedDriver?.pairId ?? null}
                zoomScale={zoomWaterfall}
                onSelectDriver={(id) => setSelectedDriverId(id)}
              />
            </div>
          </div>

          {/* Selected Driver Inspector Card */}
          <div className="card">
            <div className="card-header">
              <div className="card-title-block">
                <h3 className="card-title">Driver Evidence &amp; Provenance</h3>
                <p className="card-subtitle">Strict source verification for selected bridge bar</p>
              </div>
              {selectedDriver && (
                <span className={`badge ${attributionBadgeMeta(selectedDriver.attributionStatus).className}`}>
                  {selectedDriver.attributionStatus !== "attributed" && "⚠ "}
                  {attributionBadgeMeta(selectedDriver.attributionStatus).label}
                </span>
              )}
            </div>

            <div className="card-body" style={{ display: "flex", flexDirection: "column", gap: "12px" }}>
              {selectedDriver ? (
                <div className="driver-detail-panel">
                  <div>
                    <div style={{ display: "flex", alignItems: "center", gap: "6px", flexWrap: "wrap" }}>
                      <span className="badge badge-neutral">{selectedDriver.department}</span>
                      <span className="badge badge-info">{tierLabel(selectedDriver.tier)}</span>
                    </div>
                    <div style={{ fontWeight: 700, fontSize: "15px", marginTop: "6px", color: "var(--ink-primary)" }}>
                      {selectedDriver.lineName}
                    </div>
                  </div>

                  <div className="cell-inspector-grid" style={{ gridTemplateColumns: "repeat(2, minmax(0, 1fr))" }}>
                    <div className="inspector-field">
                      <div className="inspector-field-label">
                        {report.versionAName} &rarr; {report.versionBName}
                      </div>
                      <div className="inspector-field-val">
                        {formatDollars(selectedDriver.amountA)} &rarr; {formatDollars(selectedDriver.amountB)}
                      </div>
                    </div>
                    <div className="inspector-field">
                      <div className="inspector-field-label">{report.keyMetric} Impact</div>
                      <div
                        className={`inspector-field-val ${
                          selectedDriver.metricImpact >= 0 ? "text-clean" : "text-wrong"
                        }`}
                        style={{ fontWeight: 700 }}
                      >
                        {formatSignedDollars(selectedDriver.metricImpact)}{" "}
                        <span style={{ fontWeight: 400, color: "var(--ink-muted)" }}>
                          ({formatPctOneDecimal(selectedDriver.pctChange)})
                        </span>
                      </div>
                    </div>
                  </div>

                  <div className="inspector-field">
                    <div className="inspector-field-label">Verified Attribution</div>
                    <div style={{ fontSize: "12.5px", color: "var(--ink-secondary)", display: "flex", flexDirection: "column", gap: "3px" }}>
                      <div>
                        <strong>Named Owner:</strong>{" "}
                        {selectedDriver.owner ? (
                          <span style={{ color: "var(--ink-primary)", fontWeight: 600 }}>
                            {selectedDriver.owner}
                          </span>
                        ) : (
                          <span className="text-wrong">None verified</span>
                        )}
                      </div>
                      <div>
                        <strong>Causal Reason:</strong>{" "}
                        {selectedDriver.reason ? (
                          selectedDriver.reason
                        ) : (
                          <span className="text-wrong">No verified causal explanation</span>
                        )}
                      </div>
                      {selectedDriver.sourceRef && (
                        <div>
                          <strong>Citation:</strong>{" "}
                          <span className="mono" style={{ fontSize: "11.5px", color: "var(--accent-brand)" }}>
                            {selectedDriver.sourceRef}
                          </span>
                        </div>
                      )}
                    </div>
                  </div>

                  {selectedDriver.rejectedSources.length > 0 && (
                    <div className="rejected-box">
                      <div style={{ fontSize: "11.5px", fontWeight: 700, color: "var(--sev-fragile)" }}>
                        Rejected Pseudo-Attributions ({selectedDriver.rejectedSources.length})
                      </div>
                      {selectedDriver.rejectedSources.map((rej, idx) => (
                        <div key={idx} className="rejected-item">
                          <div style={{ display: "flex", alignItems: "center", gap: "6px", flexWrap: "wrap", marginBottom: "2px" }}>
                            <span className="badge badge-fragile" style={{ fontSize: "10.5px" }}>
                              {rejectionCodeLabel(rej.rejectionCode)}
                            </span>
                            <span className="mono" style={{ fontSize: "11px", color: "var(--ink-muted)" }}>
                              {rej.sourceRef}
                            </span>
                          </div>
                          <div>{rej.explanation}</div>
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              ) : (
                <div style={{ fontSize: "12.5px", color: "var(--ink-muted)" }}>
                  No material drivers in this comparison.
                </div>
              )}

              {/* Quick Driver Selector Chips */}
              {report.materialDrivers.length > 1 && (
                <div style={{ display: "flex", flexDirection: "column", gap: "6px" }}>
                  <div className="inspector-field-label">
                    All Material Drivers ({report.materialDrivers.length})
                  </div>
                  <div style={{ display: "flex", flexWrap: "wrap", gap: "6px" }}>
                    {report.materialDrivers.map((d) => {
                      const active = selectedDriver?.pairId === d.pairId;
                      return (
                        <button
                          key={d.pairId}
                          type="button"
                          className={`preset-pill ${active ? "active" : ""}`}
                          style={{ fontSize: "11.5px", padding: "4px 9px" }}
                          onClick={() => setSelectedDriverId(d.pairId)}
                        >
                          {d.attributionStatus !== "attributed" && "⚠ "}
                          {d.lineName}{" "}
                          <span className="mono" style={{ opacity: 0.85 }}>
                            {formatCompactDollars(d.metricImpact)}
                          </span>
                        </button>
                      );
                    })}
                  </div>
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Strict Attribution Audit & Unexplained List */}
      {!report.alignment.restructureStop && (
        <div className="digest-equal-col">
          {/* Accepted Attributions + Expandable Rejected Pseudo-Attributions */}
          <div className="card">
            <div className="card-header">
              <div className="card-title-block">
                <h3 className="card-title">
                  <ShieldCheck size={15} color="var(--status-clean)" />
                  Strict Attribution Audit
                </h3>
                <p className="card-subtitle">
                  Accepted citations vs rejected proximity notes, restatements &amp; department-only owners
                </p>
              </div>
              <span className="badge badge-clean mono">
                {attributedDrivers.length} verified
              </span>
            </div>

            <div className="card-body" style={{ display: "flex", flexDirection: "column", gap: "14px" }}>
              {attributedDrivers.length === 0 ? (
                <div style={{ fontSize: "12.5px", color: "var(--ink-muted)" }}>
                  No material drivers passed strict named-owner + causal-reason verification.
                </div>
              ) : (
                <div className="table-scroll">
                  <table className="data-table">
                    <thead>
                      <tr>
                        <th>Line &amp; Dept</th>
                        <th className="num-col">Impact</th>
                        <th>Owner &amp; Cited Reason</th>
                      </tr>
                    </thead>
                    <tbody>
                      {attributedDrivers.map((d) => (
                        <tr
                          key={d.pairId}
                          className={selectedDriver?.pairId === d.pairId ? "row-selected" : ""}
                          style={{ cursor: "pointer" }}
                          onClick={() => setSelectedDriverId(d.pairId)}
                        >
                          <td>
                            <div style={{ fontWeight: 600, color: "var(--ink-primary)" }}>
                              {d.lineName}
                            </div>
                            <div style={{ fontSize: "11px", color: "var(--ink-faint)" }}>
                              {d.department}
                            </div>
                          </td>
                          <td
                            className={`num-col ${d.metricImpact >= 0 ? "text-clean" : "text-wrong"}`}
                            style={{ fontWeight: 600 }}
                          >
                            {formatSignedDollars(d.metricImpact)}
                          </td>
                          <td>
                            <div style={{ fontWeight: 600, color: "var(--ink-primary)" }}>
                              {d.owner}
                            </div>
                            <div style={{ fontSize: "12px", color: "var(--ink-secondary)" }}>
                              {d.reason}
                            </div>
                            {d.sourceRef && (
                              <div className="mono" style={{ fontSize: "11px", color: "var(--accent-brand)", marginTop: "2px" }}>
                                Source: {d.sourceRef}
                              </div>
                            )}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}

              {/* Expandable Rejected Pseudo-Attributions Audit */}
              <div style={{ borderTop: "1px solid var(--border-hairline)", paddingTop: "12px" }}>
                <button
                  type="button"
                  className="btn btn-sm"
                  onClick={() => setShowRejectedAudit((prev) => !prev)}
                  style={{ width: "100%", justifyContent: "space-between" }}
                >
                  <span style={{ display: "inline-flex", alignItems: "center", gap: "6px", fontWeight: 600 }}>
                    {showRejectedAudit ? <ChevronDown size={14} /> : <ChevronRight size={14} />}
                    Rejected Pseudo-Attributions Audit
                  </span>
                  <span
                    className={`badge mono ${
                      allRejectedRecords.length > 0 ? "badge-fragile" : "badge-neutral"
                    }`}
                  >
                    {allRejectedRecords.length} rejected
                  </span>
                </button>

                {showRejectedAudit && (
                  <div style={{ marginTop: "10px", display: "flex", flexDirection: "column", gap: "8px" }}>
                    {allRejectedRecords.length === 0 ? (
                      <div style={{ fontSize: "12px", color: "var(--ink-muted)" }}>
                        No pseudo-attributions were rejected in this scenario.
                      </div>
                    ) : (
                      allRejectedRecords.map(({ driver, rejection }, idx) => (
                        <div key={`${driver.pairId}-${idx}`} className="rejected-box">
                          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: "6px", flexWrap: "wrap" }}>
                            <span style={{ fontWeight: 600, fontSize: "12.5px", color: "var(--ink-primary)" }}>
                              {driver.department} &middot; {driver.lineName}
                            </span>
                            <span className="badge badge-fragile" style={{ fontSize: "10.5px" }}>
                              {rejectionCodeLabel(rejection.rejectionCode)}
                            </span>
                          </div>
                          <div className="mono" style={{ fontSize: "11px", color: "var(--ink-muted)" }}>
                            Source: {rejection.sourceRef}
                            {rejection.owner ? ` · Owner claimed: "${rejection.owner}"` : ""}
                            {rejection.reason ? ` · Note: "${rejection.reason}"` : ""}
                          </div>
                          <div style={{ fontSize: "12px", color: "var(--ink-secondary)" }}>
                            <strong>Why rejected:</strong> {rejection.explanation}
                          </div>
                        </div>
                      ))
                    )}
                  </div>
                )}
              </div>
            </div>
          </div>

          {/* Unexplained List Ranked by Dollar Size */}
          <div className="card">
            <div className="card-header">
              <div className="card-title-block">
                <h3 className="card-title">
                  <AlertTriangle size={15} color="var(--sev-fragile)" />
                  Unexplained List (Ranked by Dollar Size)
                </h3>
                <p className="card-subtitle">
                  Material variances lacking verified named owner + causal explanation
                </p>
              </div>
              <span
                className={`badge mono ${
                  report.unexplainedList.length > 0 ? "badge-wrong" : "badge-clean"
                }`}
              >
                {report.unexplainedList.length} open &middot;{" "}
                {(report.unexplainedShareOfNet * 100).toFixed(1)}% of net
              </span>
            </div>

            <div className="table-scroll">
              {report.unexplainedList.length === 0 ? (
                <div className="clean-empty-state">
                  <CheckCircle2 size={22} color="var(--status-clean)" />
                  <div style={{ fontWeight: 600, color: "var(--ink-primary)" }}>
                    Every material driver has a verified owner and causal citation
                  </div>
                </div>
              ) : (
                <table className="data-table">
                  <thead>
                    <tr>
                      <th>Department &amp; Line</th>
                      <th>Status</th>
                      <th className="num-col">Impact</th>
                      <th className="num-col">% Net</th>
                    </tr>
                  </thead>
                  <tbody>
                    {report.unexplainedList.map((d) => {
                      const share = absNetMove > 1e-6 ? Math.abs(d.metricImpact) / absNetMove : 0;
                      const badge = attributionBadgeMeta(d.attributionStatus);
                      return (
                        <tr
                          key={d.pairId}
                          className={selectedDriver?.pairId === d.pairId ? "row-selected" : ""}
                          style={{ cursor: "pointer" }}
                          onClick={() => setSelectedDriverId(d.pairId)}
                        >
                          <td>
                            <div style={{ fontWeight: 600, color: "var(--ink-primary)" }}>
                              {d.lineName}
                            </div>
                            <div style={{ fontSize: "11.5px", color: "var(--ink-muted)" }}>
                              {d.department}
                              {d.owner ? ` · Owner: ${d.owner}` : ""}
                            </div>
                          </td>
                          <td>
                            <span className={`badge ${badge.className}`}>{badge.label}</span>
                          </td>
                          <td
                            className={`num-col ${d.metricImpact >= 0 ? "text-clean" : "text-wrong"}`}
                            style={{ fontWeight: 600 }}
                          >
                            {formatSignedDollars(d.metricImpact)}
                          </td>
                          <td className="num-col">{(share * 100).toFixed(1)}%</td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Department Table + Cross-Round Open Items Tracker */}
      <div className="digest-equal-col">
        <div className="card">
          <div className="card-header">
            <div className="card-title-block">
              <h3 className="card-title">Department Summary (Including Flat Departments)</h3>
              <p className="card-subtitle">
                Complete rollup across all departments — unchanged departments remain explicitly visible
              </p>
            </div>
          </div>
          <div className="table-scroll">
            <table className="data-table">
              <thead>
                <tr>
                  <th>Department</th>
                  <th className="num-col">{report.versionAName}</th>
                  <th className="num-col">{report.versionBName}</th>
                  <th className="num-col">Delta</th>
                  <th>Direction</th>
                  <th>Audit</th>
                </tr>
              </thead>
              <tbody>
                {report.departmentTable.map((row) => (
                  <tr key={row.department}>
                    <td style={{ fontWeight: 600, color: "var(--ink-primary)" }}>
                      {row.department}
                    </td>
                    <td className="num-col">{formatDollars(row.versionA)}</td>
                    <td className="num-col">{formatDollars(row.versionB)}</td>
                    <td
                      className={`num-col ${
                        row.direction === "flat"
                          ? ""
                          : row.metricImpact >= 0
                            ? "text-clean"
                            : "text-wrong"
                      }`}
                      style={{ fontWeight: row.direction === "flat" ? 400 : 600 }}
                    >
                      {row.direction === "flat" ? "$0" : formatSignedDollars(row.delta)}
                    </td>
                    <td>
                      {row.direction === "flat" ? (
                        <span className="badge badge-neutral">
                          <Minus size={11} />
                          Flat
                        </span>
                      ) : row.direction === "up" ? (
                        <span className="badge badge-info">
                          <ArrowUpRight size={11} />
                          Up
                        </span>
                      ) : (
                        <span className="badge badge-neutral">
                          <ArrowDownRight size={11} />
                          Down
                        </span>
                      )}
                    </td>
                    <td>
                      <div style={{ display: "flex", gap: "4px", flexWrap: "wrap" }}>
                        {row.attributedCount > 0 && (
                          <span className="badge badge-clean mono" style={{ fontSize: "10.5px" }}>
                            {row.attributedCount} attr
                          </span>
                        )}
                        {row.unexplainedCount > 0 && (
                          <span className="badge badge-wrong mono" style={{ fontSize: "10.5px" }}>
                            {row.unexplainedCount} open
                          </span>
                        )}
                        {row.attributedCount === 0 && row.unexplainedCount === 0 && (
                          <span style={{ fontSize: "11.5px", color: "var(--ink-faint)" }}>—</span>
                        )}
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>

        {/* Cross-Round Open Items Tracker */}
        <div className="card">
          <div className="card-header">
            <div className="card-title-block">
              <h3 className="card-title">Cross-Round Open Items Tracker</h3>
              <p className="card-subtitle">
                {report.priorDigestDate
                  ? `Carried forward from prior digest (${report.priorDigestDate})`
                  : "Tracks unresolved variances across budget cycles and escalates stale items"}
              </p>
            </div>
            <span className="badge badge-neutral mono">{report.openItems.length} tracked</span>
          </div>

          <div className="table-scroll">
            {report.openItems.length === 0 ? (
              <div className="clean-empty-state">
                <CheckCircle2 size={20} color="var(--status-clean)" />
                <div style={{ fontSize: "12.5px" }}>
                  No carried open items from prior budget rounds.
                </div>
              </div>
            ) : (
              <table className="data-table">
                <thead>
                  <tr>
                    <th>Department &amp; Line</th>
                    <th>Status</th>
                    <th className="num-col">Amount</th>
                    <th>Rounds &amp; Detail</th>
                  </tr>
                </thead>
                <tbody>
                  {report.openItems.map((item, idx) => (
                    <tr key={`${item.department}-${item.lineName}-${idx}`}>
                      <td>
                        <div style={{ fontWeight: 600, color: "var(--ink-primary)" }}>
                          {item.lineName}
                        </div>
                        <div style={{ fontSize: "11px", color: "var(--ink-faint)" }}>
                          {item.department}
                        </div>
                      </td>
                      <td>
                        {item.status === "resolved" ? (
                          <span className="badge badge-clean">Resolved</span>
                        ) : item.status === "stale" || item.escalate ? (
                          <span className="badge badge-wrong">Stale — Escalated</span>
                        ) : (
                          <span className="badge badge-fragile">Still open</span>
                        )}
                      </td>
                      <td className="num-col">{formatSignedDollars(item.amount)}</td>
                      <td>
                        <div className="mono" style={{ fontSize: "11px", color: "var(--ink-faint)" }}>
                          {item.roundsOpen} round{item.roundsOpen === 1 ? "" : "s"}
                        </div>
                        <div style={{ fontSize: "12px", color: "var(--ink-secondary)" }}>
                          {item.detail}
                        </div>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}

interface WaterfallBridgeSvgProps {
  bars: WaterfallBarItem[];
  selectedId: string | null;
  zoomScale: boolean;
  onSelectDriver: (pairId: string) => void;
}

function WaterfallBridgeSvg({
  bars,
  selectedId,
  zoomScale,
  onSelectDriver,
}: WaterfallBridgeSvgProps) {
  const width = Math.max(640, bars.length * 102 + 96);
  const height = 318;
  const padLeft = 74;
  const padRight = 24;
  const padTop = 36;
  const padBottom = 78;
  const plotW = width - padLeft - padRight;
  const plotH = height - padTop - padBottom;

  // Running bridge endpoints (exclude anchor floor=0 so Zoom mode focuses on the movement band)
  const movementVals = bars.flatMap((b) =>
    b.kind === "anchor" ? [b.end] : [b.start, b.end]
  );
  const minMove = Math.min(...movementVals);
  const maxMove = Math.max(...movementVals);
  const moveSpan = Math.max(maxMove - minMove, 1);

  const canZoom = zoomScale && minMove > 0 && moveSpan < maxMove * 0.45;
  const yMin = canZoom
    ? Math.max(0, minMove - moveSpan * 0.35)
    : Math.min(0, minMove) - Math.max(maxMove - Math.min(0, minMove), 1) * 0.08;
  const yMax = canZoom
    ? maxMove + moveSpan * 0.25
    : Math.max(0, maxMove) + Math.max(maxMove - Math.min(0, minMove), 1) * 0.14;

  const toY = (val: number) => padTop + ((yMax - val) / Math.max(yMax - yMin, 1)) * plotH;
  const floorY = padTop + plotH;

  const tickCount = 5;
  const ticks: number[] = [];
  for (let i = 0; i <= tickCount; i += 1) {
    ticks.push(yMin + ((yMax - yMin) * i) / tickCount);
  }

  const slotW = plotW / Math.max(bars.length, 1);
  const barW = Math.min(58, Math.max(28, slotW * 0.56));
  const zeroY = toY(0);

  return (
    <div className="waterfall-wrap">
      <svg
        className="waterfall-svg"
        viewBox={`0 0 ${width} ${height}`}
        role="img"
        aria-label="Interactive budget change waterfall bridge"
      >
        {/* Horizontal Gridlines & Y-Axis Ticks */}
        {ticks.map((t, idx) => {
          const y = toY(t);
          return (
            <g key={idx}>
              <line
                x1={padLeft}
                x2={width - padRight}
                y1={y}
                y2={y}
                stroke="#e5e7eb"
                strokeWidth="1"
              />
              <text
                x={padLeft - 8}
                y={y + 4}
                textAnchor="end"
                fill="#64748b"
                fontSize="10.5"
                fontFamily="JetBrains Mono, monospace"
              >
                {formatCompactDollars(t)}
              </text>
            </g>
          );
        })}

        {/* Zero baseline or zoomed axis-floor indicator */}
        {yMin <= 0 && yMax >= 0 ? (
          <line
            x1={padLeft}
            x2={width - padRight}
            y1={zeroY}
            y2={zeroY}
            stroke="#94a3b8"
            strokeWidth="1.2"
          />
        ) : (
          <line
            x1={padLeft}
            x2={width - padRight}
            y1={floorY}
            y2={floorY}
            stroke="#cbd5e1"
            strokeWidth="1.2"
            strokeDasharray="4 3"
          />
        )}

        {/* Dashed connector lines between sequential bars */}
        {bars.map((bar, idx) => {
          if (idx >= bars.length - 1) return null;
          const x1 = padLeft + idx * slotW + (slotW + barW) / 2;
          const x2 = padLeft + (idx + 1) * slotW + (slotW - barW) / 2;
          const connY = toY(bar.end);
          return (
            <line
              key={`conn-${bar.id}`}
              x1={x1}
              x2={x2}
              y1={connY}
              y2={connY}
              stroke="#94a3b8"
              strokeWidth="1"
              strokeDasharray="3 3"
            />
          );
        })}

        {/* Bars */}
        {bars.map((bar, idx) => {
          const cx = padLeft + idx * slotW + slotW / 2;
          const x = cx - barW / 2;
          const yStart = bar.kind === "anchor" ? (canZoom ? floorY : zeroY) : toY(bar.start);
          const yEnd = toY(bar.end);
          const topY = Math.min(yStart, yEnd);
          const rectH = Math.max(Math.abs(yEnd - yStart), 5);

          const isSelected = Boolean(bar.driver && selectedId === bar.id);
          const fill =
            bar.kind === "anchor"
              ? "#0f172a"
              : bar.kind === "favorable"
                ? "#15803d"
                : bar.kind === "adverse"
                  ? "#b91c1c"
                  : "#64748b";

          const valueLabel =
            bar.kind === "anchor"
              ? formatCompactDollars(bar.end)
              : bar.delta >= 0
                ? `+${formatCompactDollars(bar.delta)}`
                : formatCompactDollars(bar.delta);

          const shortLabel =
            bar.label.length > 15 ? `${bar.label.slice(0, 14)}…` : bar.label;

          return (
            <g
              key={bar.id}
              className="waterfall-bar-group"
              onClick={() => {
                if (bar.driver) onSelectDriver(bar.id);
              }}
              style={{ cursor: bar.driver ? "pointer" : "default" }}
            >
              {isSelected && (
                <rect
                  x={x - 4}
                  y={topY - 4}
                  width={barW + 8}
                  height={rectH + 8}
                  rx={5}
                  fill="rgba(29, 78, 216, 0.12)"
                  stroke="#1d4ed8"
                  strokeWidth="1.8"
                />
              )}

              <rect
                className="wf-bar-rect"
                x={x}
                y={topY}
                width={barW}
                height={rectH}
                rx={3}
                fill={fill}
                fillOpacity={bar.unexplained ? 0.84 : 0.94}
                stroke={bar.unexplained ? "#b45309" : "none"}
                strokeWidth={bar.unexplained ? 2.2 : 0}
                strokeDasharray={bar.unexplained ? "5 2.5" : undefined}
              />

              {/* Subtle axis-break notch on zoomed anchor bars */}
              {bar.kind === "anchor" && canZoom && rectH > 26 && (
                <g aria-hidden="true">
                  <path
                    d={`M ${x - 1} ${floorY - 11} L ${x + barW + 1} ${floorY - 17}`}
                    stroke="#ffffff"
                    strokeWidth="2.4"
                  />
                  <path
                    d={`M ${x - 1} ${floorY - 6} L ${x + barW + 1} ${floorY - 12}`}
                    stroke="#ffffff"
                    strokeWidth="2.4"
                  />
                </g>
              )}

              {/* Value label above bar */}
              <text
                x={cx}
                y={topY - 8}
                textAnchor="middle"
                fill={
                  bar.unexplained
                    ? "#b45309"
                    : bar.kind === "favorable"
                      ? "#15803d"
                      : bar.kind === "adverse"
                        ? "#b91c1c"
                        : "#0f172a"
                }
                fontSize="11"
                fontWeight="700"
                fontFamily="JetBrains Mono, monospace"
              >
                {bar.unexplained ? `⚠ ${valueLabel}` : valueLabel}
              </text>

              {/* X-axis primary label */}
              <text
                x={cx}
                y={height - padBottom + 20}
                textAnchor="middle"
                fill={isSelected ? "#1d4ed8" : "#0f172a"}
                fontSize="11"
                fontWeight={isSelected || bar.kind === "anchor" ? "700" : "500"}
                fontFamily="Inter, sans-serif"
              >
                {shortLabel}
              </text>

              {/* X-axis secondary sublabel */}
              {bar.subLabel && (
                <text
                  x={cx}
                  y={height - padBottom + 35}
                  textAnchor="middle"
                  fill="#64748b"
                  fontSize="10"
                  fontFamily="Inter, sans-serif"
                >
                  {bar.subLabel.length > 16 ? `${bar.subLabel.slice(0, 15)}…` : bar.subLabel}
                </text>
              )}
            </g>
          );
        })}
      </svg>
    </div>
  );
}
