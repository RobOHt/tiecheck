import type {
  BridgeDriver,
  BudgetDigestInput,
  BudgetDigestReport,
} from "../types.js";
import { alignBudgetVersions } from "./aligner.js";
import { carryForwardOpenItems, evaluateAttributions } from "./attribution.js";
import { buildMetricBridge } from "./bridge.js";

function formatNumber(n: number): string {
  const isInt = Math.abs(n - Math.round(n)) < 1e-6;
  return Math.abs(n).toLocaleString("en-US", {
    minimumFractionDigits: isInt ? 0 : 2,
    maximumFractionDigits: isInt ? 0 : 2,
  });
}

function formatDollars(n: number): string {
  const sign = n < 0 ? "-" : "";
  return `${sign}$${formatNumber(n)}`;
}

function formatSignedDollars(n: number): string {
  if (Math.abs(n) < 1e-9) return "$0";
  const sign = n > 0 ? "+" : "-";
  return `${sign}$${formatNumber(n)}`;
}

function formatSignedRaw(n: number): string {
  if (Math.abs(n) < 1e-9) return "0";
  const sign = n > 0 ? "+" : "-";
  return `${sign}${formatNumber(n)}`;
}

function formatPct(ratio: number | null): string {
  if (ratio === null) return "[unknown]";
  return `${(ratio * 100).toFixed(1)}%`;
}

function formatPts(pts: number | null): string {
  if (pts === null) return "";
  const sign = pts > 0 ? "+" : "";
  return `${sign}${pts.toFixed(1)} pts`;
}

function formatDriverReasonTag(d: BridgeDriver): string {
  switch (d.attributionStatus) {
    case "attributed":
      return `${d.reason ?? "[unknown]"} (${d.owner ?? "[unknown]"})`;
    case "owner_without_reason":
      return `⚠ unexplained — ${d.owner ?? "[unknown]"} changed this; no reason given`;
    case "unowned":
      return `⚠ unowned — Reason stated; no one attached to it (${d.reason ?? "[unknown]"})`;
    case "unexplained":
      return "⚠ unexplained";
  }
}

function formatUnexplainedLineDetail(d: BridgeDriver): string {
  switch (d.attributionStatus) {
    case "owner_without_reason":
      return `${d.owner ?? "[unknown]"} changed this; no reason given`;
    case "unowned":
      return `Reason stated; no one attached to it — "${d.reason ?? "[unknown]"}"`;
    default:
      return "no owner, no reason";
  }
}

/**
 * Format a BudgetDigestReport into Aleph's exact 5-block output template
 * (references/output-template.md):
 *   1. Headline
 *   2. Alignment + Bridge
 *   3. Department table
 *   4. Unexplained list
 *   5. Open items
 */
export function formatBudgetDigestMarkdown(report: BudgetDigestReport): string {
  const lines: string[] = [];

  // Block 1: The Headline
  lines.push("## 1. Headline");
  lines.push("");

  if (report.alignment.restructureStop && report.alignment.restructureReason) {
    lines.push(`> **RESTRUCTURE STOP:** ${report.alignment.restructureReason}`);
    lines.push("");
  }

  const ptsSuffix =
    report.marginDeltaPts !== null ? ` (${formatPts(report.marginDeltaPts)})` : "";
  lines.push(
    `${report.keyMetric} moved from ${formatDollars(report.metricA)} to ${formatDollars(
      report.metricB
    )} — ${formatSignedDollars(report.netMovement)}${ptsSuffix} between ${
      report.versionAName
    } and ${report.versionBName}.`
  );
  lines.push("");

  const topThree = report.materialDrivers.slice(0, 3);
  if (topThree.length > 0) {
    const topPct = Math.round(report.topThreeShareOfNet * 100);
    lines.push(`Three changes did ${topPct}% of it:`);
    topThree.forEach((d, idx) => {
      lines.push(
        `  ${idx + 1}. ${d.department} · ${d.lineName} — ${formatSignedDollars(
          d.metricImpact
        )} · ${formatDriverReasonTag(d)}`
      );
    });
  } else {
    lines.push("No material changes exceeded materiality thresholds between these versions.");
  }

  // Block 2: Alignment + The Bridge
  lines.push("");
  lines.push("## 2. Alignment & Bridge");
  lines.push("");

  const align = report.alignment;
  const proposedPart =
    align.proposedRenameCount > 0
      ? ` · ${align.proposedRenameCount} proposed rename${
          align.proposedRenameCount === 1 ? "" : "s"
        }`
      : "";
  lines.push(
    `Aligned ${align.alignedCount} of ${align.totalUniqueCount} lines · ${align.renamedCount} renamed · ${align.addedCount} added · ${align.removedCount} removed${proposedPart}`
  );
  lines.push("");

  if (report.structuralRenames.length > 0) {
    lines.push("Structural renames (not budget changes):");
    for (const r of report.structuralRenames) {
      lines.push(
        `  - ${r.department}: "${r.lineA?.name ?? "[unknown]"}" → "${
          r.lineB?.name ?? r.canonicalName
        }" (${formatDollars(r.amountB)}, $0 delta)`
      );
    }
    lines.push("");
  }

  if (report.proposedRenames.length > 0) {
    lines.push("Proposed renames (awaiting confirmation — not auto-accepted):");
    for (const p of report.proposedRenames) {
      lines.push(
        `  - ${p.department}: "${p.lineA?.name ?? "[unknown]"}" → "${
          p.lineB?.name ?? p.canonicalName
        }" (${formatDollars(p.amountA)} → ${formatDollars(p.amountB)})`
      );
    }
    lines.push("");
  }

  lines.push(report.signConvention);
  if (report.residualGuardTriggered) {
    lines.push(
      `Residual guard triggered: materiality thresholds auto-lowered to ${(
        report.effectiveRelativeThreshold * 100
      ).toFixed(1)}% relative / ${formatDollars(
        Math.round(report.effectiveAbsoluteThreshold)
      )} absolute to keep residual ≤ 15%.`
    );
  }
  lines.push("");

  lines.push("```");
  lines.push(`${report.keyMetric}, ${report.versionAName} → ${report.versionBName}`);
  lines.push("");
  const marginAStr = report.marginA !== null ? `    ${formatPct(report.marginA)}` : "";
  const marginBStr = report.marginB !== null ? `    ${formatPct(report.marginB)}` : "";
  const ptsStr = report.marginDeltaPts !== null ? `    ${formatPts(report.marginDeltaPts)}` : "";

  lines.push(
    `  ${report.versionAName.padEnd(40)} ${formatDollars(report.metricA).padStart(14)}${marginAStr}`
  );
  for (const d of report.materialDrivers) {
    const label = `${d.department} · ${d.lineName}`.slice(0, 38);
    lines.push(
      `    ${label.padEnd(38)} ${formatSignedRaw(d.metricImpact).padStart(14)}    ${formatDriverReasonTag(
        d
      )}`
    );
  }
  if (report.residualCount > 0 || Math.abs(report.residualImpact) > 1e-9) {
    const resLabel = `Other movement (${report.residualCount} lines)`;
    lines.push(
      `    ${resLabel.padEnd(38)} ${formatSignedRaw(report.residualImpact).padStart(14)}    residual (${(
        report.residualShare * 100
      ).toFixed(1)}% of net)`
    );
  }
  lines.push(
    `  ${report.versionBName.padEnd(40)} ${formatDollars(report.metricB).padStart(14)}${marginBStr}`
  );
  lines.push(`  ${"".padEnd(40)} ${"─".repeat(14)}`);
  lines.push(
    `  ${"Net movement".padEnd(40)} ${formatSignedRaw(report.netMovement).padStart(14)}${ptsStr}`
  );
  lines.push("```");
  lines.push("");
  lines.push(
    report.bridgeTiesExactly
      ? `Bridge tie check: EXACT (tie error ${formatDollars(report.bridgeTieError)}).`
      : `⚠ Bridge tie check FAILED (discrepancy ${formatDollars(report.bridgeTieError)} — never plugged).`
  );

  // Block 3: Department Table
  lines.push("");
  lines.push("## 3. Department Table");
  lines.push("");
  lines.push(
    `| Department | ${report.versionAName} | ${report.versionBName} | Δ | Direction | Attributed | Unexplained |`
  );
  lines.push("|---|---:|---:|---:|:---:|---:|---:|");
  for (const row of report.departmentTable) {
    const arrow = row.direction === "up" ? "▲" : row.direction === "down" ? "▼" : "–";
    lines.push(
      `| ${row.department} | ${formatDollars(row.versionA)} | ${formatDollars(
        row.versionB
      )} | ${formatSignedDollars(row.delta)} | ${arrow} | ${row.attributedCount} | ${
        row.unexplainedCount
      } |`
    );
  }

  // Block 4: The Unexplained List
  lines.push("");
  lines.push("## 4. Unexplained List");
  lines.push("");

  if (report.noAttributionSourceSupplied) {
    lines.push(
      "> No attribution source was supplied (no change log, cell comments, or email trail). Every material change below is unexplained because no source was provided."
    );
    lines.push("");
  }

  if (report.unexplainedList.length === 0) {
    lines.push("Every material change is attributed to an owner and a stated reason.");
  } else {
    const sharePct = Math.round(report.unexplainedShareOfNet * 100);
    lines.push(
      `UNEXPLAINED — ${report.unexplainedList.length} change${
        report.unexplainedList.length === 1 ? "" : "s"
      }, ${formatDollars(report.unexplainedTotalAbs)} (${sharePct}% of net movement)`
    );
    lines.push("");
    for (const d of report.unexplainedList) {
      lines.push(
        `  ${formatDollars(Math.abs(d.metricImpact)).padStart(10)}   ${d.department} · ${
          d.lineName
        }   ${formatUnexplainedLineDetail(d)}`
      );
    }
  }

  // Block 5: Open Items
  lines.push("");
  lines.push("## 5. Open Items");
  lines.push("");

  if (report.openItems.length === 0 && !report.priorDigestDate) {
    lines.push("First run — no prior items to carry forward.");
  } else {
    lines.push(`OPEN ITEMS — carried from ${report.priorDigestDate ?? "[unknown]"}`);
    lines.push("");

    const resolved = report.openItems.filter((i) => i.status === "resolved");
    const stale = report.openItems.filter((i) => i.status === "stale");
    const stillOpen = report.openItems.filter((i) => i.status === "still_open");

    if (resolved.length > 0) {
      lines.push(`  Resolved (${resolved.length})`);
      for (const item of resolved) {
        lines.push(
          `    ${formatDollars(item.amount).padStart(10)}  ${item.department} · ${
            item.lineName
          } — ${item.detail}`
        );
      }
      lines.push("");
    }

    if (stale.length > 0) {
      lines.push(`  Stale — Escalate (${stale.length})`);
      for (const item of stale) {
        lines.push(
          `    ${formatDollars(item.amount).padStart(10)}  ${item.department} · ${
            item.lineName
          } — ${item.detail} ⚠`
        );
      }
      lines.push("");
    }

    if (stillOpen.length > 0) {
      lines.push(`  Still open (${stillOpen.length})`);
      for (const item of stillOpen) {
        const warn = item.escalate ? " ⚠" : "";
        lines.push(
          `    ${formatDollars(item.amount).padStart(10)}  ${item.department} · ${
            item.lineName
          } — ${item.detail}${warn}`
        );
      }
    }
  }

  return lines.join("\n").trimEnd();
}

/**
 * Run the full deterministic Budget Change Digest pipeline per Aleph v1.0.0:
 *   1. 4-tier identity alignment + 10% restructure circuit breaker
 *   2. Strict non-hallucination attribution evaluation
 *   3. Exact-tying key-metric bridge + 15% residual auto-lowering guard
 *   4. Cross-round open-item escalation
 *   5. Constant 5-block markdown output
 */
export function buildBudgetChangeDigest(input: BudgetDigestInput): BudgetDigestReport {
  const alignment = alignBudgetVersions(
    input.versionA,
    input.versionB,
    input.keyMetric,
    input.confirmedRenames
  );

  const noAttributionSourceSupplied = input.attributions.length === 0;
  const attributionMap = evaluateAttributions(alignment.pairs, input.attributions);

  const bridge = buildMetricBridge({
    keyMetric: input.keyMetric,
    versionA: input.versionA,
    versionB: input.versionB,
    alignment,
    attributionMap,
    relativeMateriality: input.relativeMateriality,
    absoluteMaterialityRatio: input.absoluteMaterialityRatio,
    maxResidualShare: input.maxResidualShare,
    enableResidualGuard: true,
  });

  const openItems = carryForwardOpenItems(
    input.priorOpenItems,
    bridge.allDrivers,
    input.versionB.versionName
  );

  const priorDigestDate =
    input.priorDigestDate ?? input.priorOpenItems?.[0]?.priorDigestDate;

  const report: BudgetDigestReport = {
    keyMetric: input.keyMetric,
    signConvention: bridge.signConvention,
    versionAName: input.versionA.versionName,
    versionBName: input.versionB.versionName,
    metricA: bridge.metricA,
    metricB: bridge.metricB,
    revenueA: bridge.revenueA,
    revenueB: bridge.revenueB,
    marginA: bridge.marginA,
    marginB: bridge.marginB,
    netMovement: bridge.netMovement,
    marginDeltaPts: bridge.marginDeltaPts,
    alignment,
    structuralRenames: bridge.structuralRenames,
    proposedRenames: bridge.proposedRenames,
    materialDrivers: bridge.materialDrivers,
    residualImpact: bridge.residualImpact,
    residualCount: bridge.residualCount,
    residualShare: bridge.residualShare,
    residualGuardTriggered: bridge.residualGuardTriggered,
    effectiveRelativeThreshold: bridge.effectiveRelativeThreshold,
    effectiveAbsoluteThreshold: bridge.effectiveAbsoluteThreshold,
    bridgeTiesExactly: bridge.bridgeTiesExactly,
    bridgeTieError: bridge.bridgeTieError,
    departmentTable: bridge.departmentTable,
    unexplainedList: bridge.unexplainedList,
    unexplainedTotalAbs: bridge.unexplainedTotalAbs,
    unexplainedShareOfNet: bridge.unexplainedShareOfNet,
    noAttributionSourceSupplied,
    openItems,
    priorDigestDate,
    topThreeShareOfNet: bridge.topThreeShareOfNet,
    markdown: "",
  };

  report.markdown = formatBudgetDigestMarkdown(report);
  return report;
}
