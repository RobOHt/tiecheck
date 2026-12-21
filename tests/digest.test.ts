import { describe, expect, it } from "vitest";
import { alignBudgetVersions, normalizeLineName } from "../src/digest/aligner.js";
import {
  carryForwardOpenItems,
  evaluateAttributions,
  isDepartmentOnlyOwner,
  isRestatementReason,
} from "../src/digest/attribution.js";
import {
  buildPermissiveAttributionBaseline,
  buildPositionalDiffBaseline,
} from "../src/digest/baselines.js";
import { buildMetricBridge } from "../src/digest/bridge.js";
import {
  buildBudgetChangeDigest,
  formatBudgetDigestMarkdown,
} from "../src/digest/digest.js";
import {
  buildDefaultBudgetDigestInput,
  buildNoLogBudgetDigestInput,
  buildRestructureBudgetDigestInput,
  DIGEST_FIXTURE_PRESETS,
} from "../src/digest/fixtures.js";
import { createMcpHandler, TIECHECK_MCP_TOOLS } from "../src/mcp/contract.js";
import type {
  AttributionSourceRecord,
  BudgetDigestInput,
  BudgetLine,
  BudgetVersion,
  PriorOpenItem,
} from "../src/types.js";

function deterministicShuffle<T>(items: T[], seed: number): T[] {
  const arr = [...items];
  let s = seed >>> 0;
  for (let i = arr.length - 1; i > 0; i--) {
    s = (Math.imul(1664525, s) + 1013904223) >>> 0;
    const j = s % (i + 1);
    [arr[i], arr[j]] = [arr[j], arr[i]];
  }
  return arr;
}

describe("normalizeLineName", () => {
  it("folds all Aleph standard abbreviations, punctuation, case, and whitespace", () => {
    expect(normalizeLineName("T&E")).toBe("travel and entertainment");
    expect(normalizeLineName("  Travel & Entertainment  ")).toBe("travel and entertainment");
    expect(normalizeLineName("SW Licenses & Infra")).toBe("software licenses and infrastructure");
    expect(normalizeLineName("Software Licenses and Infrastructure")).toBe(
      "software licenses and infrastructure"
    );
    expect(normalizeLineName("Mktg — Events & Prof. Svcs.")).toBe(
      "marketing events and professional services"
    );
    expect(normalizeLineName("Eng Salaries")).toBe("engineering salaries");
    expect(normalizeLineName("S&M Operations")).toBe("sales and marketing operations");
    expect(normalizeLineName("G&A Overhead")).toBe("general and administrative overhead");
  });
});

describe("alignBudgetVersions (4-tier identity alignment + restructure guard)", () => {
  it("matches strictly on identity across all 4 tiers and never row position", () => {
    const versionA: BudgetVersion = {
      versionName: "v3",
      asOfDate: "2026-11-09",
      lines: [
        { id: "GL-6200", department: "COGS", name: "Cloud hosting", kind: "cogs", amount: 424_000 },
        { department: "Sales", name: "Sales commission", kind: "opex", amount: 2_000_000 },
        { department: "Sales", name: "T&E", kind: "opex", amount: 150_000 },
        { department: "Product", name: "Design tools", kind: "opex", amount: 96_000 },
        { department: "Engineering", name: "Legacy QA rack", kind: "opex", amount: 40_000 },
        { id: "GL-4100", department: "Revenue", name: "Subscriptions", kind: "revenue", amount: 10_000_000 },
        { id: "GL-6100", department: "Engineering", name: "Salaries", kind: "opex", amount: 5_000_000 },
        { id: "GL-6600", department: "G&A", name: "Office rent", kind: "opex", amount: 300_000 },
        { id: "GL-6500", department: "Marketing", name: "Paid media", kind: "opex", amount: 800_000 },
        { id: "GL-6510", department: "Marketing", name: "Agency", kind: "opex", amount: 200_000 },
        { id: "GL-6520", department: "Marketing", name: "Events", kind: "opex", amount: 100_000 },
        { id: "GL-6530", department: "Marketing", name: "Content", kind: "opex", amount: 120_000 },
        { id: "GL-6540", department: "Marketing", name: "Swag", kind: "opex", amount: 50_000 },
        { id: "GL-6550", department: "Marketing", name: "PR", kind: "opex", amount: 90_000 },
        { id: "GL-6560", department: "Marketing", name: "SEO", kind: "opex", amount: 70_000 },
        { id: "GL-6570", department: "Marketing", name: "Webinars", kind: "opex", amount: 60_000 },
        { id: "GL-6580", department: "Marketing", name: "Partners", kind: "opex", amount: 85_000 },
        { id: "GL-6590", department: "Marketing", name: "Ops tools", kind: "opex", amount: 75_000 },
        { id: "GL-6595", department: "Marketing", name: "Research", kind: "opex", amount: 65_000 },
        { id: "GL-6599", department: "Marketing", name: "Field", kind: "opex", amount: 55_000 },
      ],
    };

    const versionB: BudgetVersion = {
      versionName: "v4",
      asOfDate: "2026-11-16",
      lines: [
        // Completely reversed/shuffled order + renames + add/remove
        { department: "Product", name: "Figma & design tooling", kind: "opex", amount: 96_000 },
        { department: "Engineering", name: "SOC2 compliance", kind: "opex", amount: 45_000 },
        { id: "GL-6200", department: "COGS", name: "Cloud & infrastructure", kind: "cogs", amount: 424_000 },
        { department: "sales", name: "Travel & Entertainment", kind: "opex", amount: 150_000 },
        { department: "SALES", name: "Sales commission", kind: "opex", amount: 2_200_000 },
        { id: "GL-4100", department: "Revenue", name: "Subscriptions", kind: "revenue", amount: 10_000_000 },
        { id: "GL-6100", department: "Engineering", name: "Salaries", kind: "opex", amount: 5_000_000 },
        { id: "GL-6600", department: "G&A", name: "Office rent", kind: "opex", amount: 300_000 },
        { id: "GL-6500", department: "Marketing", name: "Paid media", kind: "opex", amount: 800_000 },
        { id: "GL-6510", department: "Marketing", name: "Agency", kind: "opex", amount: 200_000 },
        { id: "GL-6520", department: "Marketing", name: "Events", kind: "opex", amount: 100_000 },
        { id: "GL-6530", department: "Marketing", name: "Content", kind: "opex", amount: 120_000 },
        { id: "GL-6540", department: "Marketing", name: "Swag", kind: "opex", amount: 50_000 },
        { id: "GL-6550", department: "Marketing", name: "PR", kind: "opex", amount: 90_000 },
        { id: "GL-6560", department: "Marketing", name: "SEO", kind: "opex", amount: 70_000 },
        { id: "GL-6570", department: "Marketing", name: "Webinars", kind: "opex", amount: 60_000 },
        { id: "GL-6580", department: "Marketing", name: "Partners", kind: "opex", amount: 85_000 },
        { id: "GL-6590", department: "Marketing", name: "Ops tools", kind: "opex", amount: 75_000 },
        { id: "GL-6595", department: "Marketing", name: "Research", kind: "opex", amount: 65_000 },
        { id: "GL-6599", department: "Marketing", name: "Field", kind: "opex", amount: 55_000 },
      ],
    };

    const result = alignBudgetVersions(versionA, versionB, "EBITDA");

    const cloud = result.pairs.find((p) => p.lineA?.id === "GL-6200");
    expect(cloud?.tier).toBe("tier1_stable_key");
    expect(cloud?.isStructuralRename).toBe(true);
    expect(cloud?.needsConfirmation).toBe(false);
    expect(cloud?.lineDelta).toBe(0);

    const comm = result.pairs.find((p) => p.canonicalName === "Sales commission");
    expect(comm?.tier).toBe("tier2_exact_name");
    expect(comm?.metricImpact).toBe(-200_000);

    const te = result.pairs.find((p) => p.canonicalName === "Travel & Entertainment");
    expect(te?.tier).toBe("tier3_normalized_name");
    expect(te?.isStructuralRename).toBe(true);
    expect(te?.lineDelta).toBe(0);

    const design = result.pairs.find((p) => p.canonicalName === "Figma & design tooling");
    expect(design?.tier).toBe("tier4_proposed_rename");
    expect(design?.needsConfirmation).toBe(true);
    expect(design?.isStructuralRename).toBe(true);

    const added = result.pairs.find((p) => p.canonicalName === "SOC2 compliance");
    expect(added?.tier).toBe("added");
    expect(added?.metricImpact).toBe(-45_000);

    const removed = result.pairs.find((p) => p.canonicalName === "Legacy QA rack");
    expect(removed?.tier).toBe("removed");
    expect(removed?.metricImpact).toBe(40_000);

    expect(result.restructureStop).toBe(false);
    expect(result.proposedRenameCount).toBe(1);
    expect(result.addedCount).toBe(1);
    expect(result.removedCount).toBe(1);

    // Confirming the Tier-4 rename removes needsConfirmation
    const confirmed = alignBudgetVersions(versionA, versionB, "EBITDA", {
      "Design tools": "Figma & design tooling",
    });
    const designConfirmed = confirmed.pairs.find(
      (p) => p.canonicalName === "Figma & design tooling"
    );
    expect(designConfirmed?.tier).toBe("tier4_proposed_rename");
    expect(designConfirmed?.needsConfirmation).toBe(false);
    expect(confirmed.proposedRenameCount).toBe(0);
  });

  it("isolates Cloud hosting -> Cloud & infrastructure at $424,000 without stable ID as Tier-4 proposed rename (not fake -$424K/+$424K)", () => {
    const versionA: BudgetVersion = {
      versionName: "v3",
      asOfDate: "2026-11-09",
      lines: [
        { department: "COGS", name: "Cloud hosting", kind: "cogs", amount: 424_000 },
      ],
    };
    const versionB: BudgetVersion = {
      versionName: "v4",
      asOfDate: "2026-11-16",
      lines: [
        { department: "COGS", name: "Cloud & infrastructure", kind: "cogs", amount: 424_000 },
      ],
    };

    const result = alignBudgetVersions(versionA, versionB, "EBITDA");
    expect(result.pairs).toHaveLength(1);
    expect(result.pairs[0].tier).toBe("tier4_proposed_rename");
    expect(result.pairs[0].needsConfirmation).toBe(true);
    expect(result.pairs[0].isStructuralRename).toBe(true);
    expect(result.pairs[0].metricImpact).toBe(0);
    expect(result.addedCount).toBe(0);
    expect(result.removedCount).toBe(0);
  });

  it("applies correct sign conventions for EBITDA, Operating Income, and Total OpEx", () => {
    const versionA: BudgetVersion = {
      versionName: "v1",
      asOfDate: "2026-01-01",
      lines: [
        { id: "R1", department: "Revenue", name: "ARR", kind: "revenue", amount: 1_000_000 },
        { id: "E1", department: "Engineering", name: "Salaries", kind: "opex", amount: 500_000 },
      ],
    };
    const versionB: BudgetVersion = {
      versionName: "v2",
      asOfDate: "2026-02-01",
      lines: [
        { id: "R1", department: "Revenue", name: "ARR", kind: "revenue", amount: 1_100_000 },
        { id: "E1", department: "Engineering", name: "Salaries", kind: "opex", amount: 550_000 },
      ],
    };

    const ebitda = alignBudgetVersions(versionA, versionB, "EBITDA");
    expect(ebitda.pairs.find((p) => p.canonicalName === "ARR")?.metricImpact).toBe(100_000);
    expect(ebitda.pairs.find((p) => p.canonicalName === "Salaries")?.metricImpact).toBe(-50_000);

    const opInc = alignBudgetVersions(versionA, versionB, "Operating Income");
    expect(opInc.pairs.find((p) => p.canonicalName === "ARR")?.metricImpact).toBe(100_000);
    expect(opInc.pairs.find((p) => p.canonicalName === "Salaries")?.metricImpact).toBe(-50_000);

    const totalOpEx = alignBudgetVersions(versionA, versionB, "Total OpEx");
    expect(totalOpEx.pairs.find((p) => p.canonicalName === "ARR")?.metricImpact).toBe(0);
    expect(totalOpEx.pairs.find((p) => p.canonicalName === "Salaries")?.metricImpact).toBe(50_000);
  });

  it("triggers the 10% restructure circuit breaker when >10% of lines fail to align", () => {
    const restructureInput = buildRestructureBudgetDigestInput();
    const result = alignBudgetVersions(
      restructureInput.versionA,
      restructureInput.versionB,
      restructureInput.keyMetric
    );
    expect(result.unmatchedRate).toBeGreaterThan(0.10);
    expect(result.restructureStop).toBe(true);
    expect(result.restructureReason).toMatch(/more than 10% of lines failed to align/i);
  });

  it("produces byte-identical digest output across 10 shuffled row orders of v3 and v4", () => {
    const baseInput = buildDefaultBudgetDigestInput();
    const reference = JSON.stringify(buildBudgetChangeDigest(baseInput));

    for (let seed = 1; seed <= 10; seed++) {
      const shuffledInput: BudgetDigestInput = {
        ...baseInput,
        versionA: {
          ...baseInput.versionA,
          lines: deterministicShuffle(baseInput.versionA.lines, seed * 31),
        },
        versionB: {
          ...baseInput.versionB,
          lines: deterministicShuffle(baseInput.versionB.lines, seed * 97 + 13),
        },
      };
      const digestJson = JSON.stringify(buildBudgetChangeDigest(shuffledInput));
      expect(digestJson).toBe(reference);
    }
  });
});

describe("attribution gate & cross-round open-item escalation", () => {
  it("detects restatements while accepting genuine causal explanations", () => {
    const restatements = [
      "increased headcount budget",
      "budget went up",
      "higher spend",
      "cost increased",
      "updated number",
      "revised amount",
      "adjusted forecast",
      "moved up",
      "line changed",
      "Increased events budget",
    ];
    for (const r of restatements) {
      expect(isRestatementReason(r)).toBe(true);
    }

    const validReasons = [
      "Two senior engineers pulled forward from Q3 to Q1 for enterprise roadmap",
      "Commission rate assumption raised from 6.5% to 7.0%",
      "SOC2 Type II penetration testing required for enterprise deals",
      "Decommissioned legacy QA servers after CI migration",
    ];
    for (const r of validReasons) {
      expect(isRestatementReason(r)).toBe(false);
    }
  });

  it("rejects department-only owners while accepting named persons", () => {
    const badOwners = [
      "Marketing",
      "Engineering",
      "Sales",
      "G&A",
      "Finance",
      "Product",
      "HR",
      "Ops",
      "Team",
      "Department",
      "Marketing Team",
    ];
    for (const o of badOwners) {
      expect(isDepartmentOnlyOwner(o)).toBe(true);
    }

    expect(isDepartmentOnlyOwner("Sarah Chen")).toBe(false);
    expect(isDepartmentOnlyOwner("Maya Patel")).toBe(false);
    expect(isDepartmentOnlyOwner("Elena Morales")).toBe(false);
  });

  it("enforces trust precedence (change_log > cell_comment > email_message > prior_resolution) and partial attribution matrix", () => {
    const vA: BudgetVersion = {
      versionName: "v3",
      asOfDate: "2026-11-09",
      lines: [
        { id: "L1", department: "Engineering", name: "Salaries", kind: "opex", amount: 1_000_000 },
        { id: "L2", department: "Marketing", name: "Events", kind: "opex", amount: 100_000 },
        { id: "L3", department: "Product", name: "Research", kind: "opex", amount: 100_000 },
        { id: "L4", department: "G&A", name: "Legal", kind: "opex", amount: 100_000 },
      ],
    };
    const vB: BudgetVersion = {
      versionName: "v4",
      asOfDate: "2026-11-16",
      lines: [
        { id: "L1", department: "Engineering", name: "Salaries", kind: "opex", amount: 1_200_000 },
        { id: "L2", department: "Marketing", name: "Events", kind: "opex", amount: 120_000 },
        { id: "L3", department: "Product", name: "Research", kind: "opex", amount: 120_000 },
        { id: "L4", department: "G&A", name: "Legal", kind: "opex", amount: 130_000 },
      ],
    };

    const alignment = alignBudgetVersions(vA, vB, "EBITDA");
    const attributions: AttributionSourceRecord[] = [
      // Trust precedence test on L1: email_message vs cell_comment vs change_log
      {
        id: "r-email",
        sourceType: "email_message",
        targetLineId: "L1",
        owner: "Email Person",
        reason: "Pulled forward two hires for Q1 launch",
        sourceRef: "Email #1",
      },
      {
        id: "r-comment",
        sourceType: "cell_comment",
        targetLineId: "L1",
        owner: "Comment Person",
        reason: "Pulled forward two hires per CTO",
        sourceRef: "Cell D5",
      },
      {
        id: "r-log",
        sourceType: "change_log",
        targetLineId: "L1",
        owner: "Sarah Chen",
        reason: "Two hires pulled forward to Q1",
        sourceRef: "Change log row 1",
      },
      // L2: named person + restatement -> owner_without_reason
      {
        id: "r-l2",
        sourceType: "change_log",
        targetLineId: "L2",
        owner: "Elena Morales",
        reason: "budget went up",
        sourceRef: "Change log row 2",
      },
      // L3: department owner + valid reason -> unowned
      {
        id: "r-l3",
        sourceType: "email_message",
        targetLineId: "L3",
        owner: "Product",
        reason: "Enterprise buyer UX benchmark study contracted for Q2 launch",
        sourceRef: "Email #2",
      },
      // L4: proximity + prior-round carryover -> unexplained
      {
        id: "r-l4-prox",
        sourceType: "cell_comment",
        targetLineId: "L4",
        owner: "Maya Patel",
        reason: "Tab header note on legal rates",
        sourceRef: "Tab header",
        isProximityOnly: true,
      },
      {
        id: "r-l4-prior",
        sourceType: "email_message",
        targetLineId: "L4",
        owner: "Maya Patel",
        reason: "Series B financing legal fees from last month",
        sourceRef: "Prior round email",
        fromPriorRound: true,
      },
    ];

    const map = evaluateAttributions(alignment.pairs, attributions);
    const l1 = map.get("id:l1")!;
    expect(l1.status).toBe("attributed");
    expect(l1.owner).toBe("Sarah Chen");
    expect(l1.sourceRef).toBe("Change log row 1");

    const l2 = map.get("id:l2")!;
    expect(l2.status).toBe("owner_without_reason");
    expect(l2.owner).toBe("Elena Morales");
    expect(l2.rejectedSources.some((r) => r.rejectionCode === "restatement")).toBe(true);

    const l3 = map.get("id:l3")!;
    expect(l3.status).toBe("unowned");
    expect(l3.owner).toBeUndefined();
    expect(l3.reason).toContain("Enterprise buyer UX benchmark");
    expect(l3.rejectedSources.some((r) => r.rejectionCode === "department_not_person")).toBe(true);

    const l4 = map.get("id:l4")!;
    expect(l4.status).toBe("unexplained");
    expect(l4.rejectedSources.some((r) => r.rejectionCode === "proximity_only")).toBe(true);
    expect(l4.rejectedSources.some((r) => r.rejectionCode === "prior_round_carryover")).toBe(true);
  });

  it("carries forward open items with resolved, stale (escalated), and 3-round still_open escalation", () => {
    const priorItems: PriorOpenItem[] = [
      { department: "Engineering", lineName: "Contractors", priorDelta: -80_000, roundsOpen: 1, priorDigestDate: "2026-11-09" },
      { department: "G&A", lineName: "Legal & professional", priorDelta: -30_000, roundsOpen: 1, priorDigestDate: "2026-11-09" },
      { department: "Marketing", lineName: "Brand & PR", priorDelta: -20_000, roundsOpen: 2, priorDigestDate: "2026-11-09" },
      { department: "Sales", lineName: "Conferences", priorDelta: -12_000, roundsOpen: 1, priorDigestDate: "2026-11-09" },
    ];

    const carried = carryForwardOpenItems(
      priorItems,
      [
        {
          pairId: "p1",
          department: "Engineering",
          lineName: "Contractors",
          tier: "tier1_stable_key",
          amountA: 640_000,
          amountB: 640_000,
          lineDelta: 0,
          metricImpact: 0,
          pctChange: 0,
          isMaterial: false,
          attributionStatus: "attributed",
          owner: "Sarah Chen",
          reason: "Q4 migration surge approved by CTO",
          rejectedSources: [],
        },
        {
          pairId: "p2",
          department: "G&A",
          lineName: "Legal & professional",
          tier: "tier1_stable_key",
          amountA: 360_000,
          amountB: 405_000,
          lineDelta: 45_000,
          metricImpact: -45_000,
          pctChange: 0.125,
          isMaterial: true,
          attributionStatus: "unexplained",
          rejectedSources: [],
        },
        {
          pairId: "p3",
          department: "Marketing",
          lineName: "Brand & PR",
          tier: "tier1_stable_key",
          amountA: 300_000,
          amountB: 300_000,
          lineDelta: 0,
          metricImpact: 0,
          pctChange: 0,
          isMaterial: false,
          attributionStatus: "unexplained",
          rejectedSources: [],
        },
        {
          pairId: "p4",
          department: "Sales",
          lineName: "Conferences",
          tier: "tier1_stable_key",
          amountA: 200_000,
          amountB: 200_000,
          lineDelta: 0,
          metricImpact: 0,
          pctChange: 0,
          isMaterial: false,
          attributionStatus: "unexplained",
          rejectedSources: [],
        },
      ],
      "v4"
    );

    const resolved = carried.find((c) => c.lineName === "Contractors")!;
    expect(resolved.status).toBe("resolved");
    expect(resolved.escalate).toBe(false);
    expect(resolved.detail).toContain("Q4 migration surge");

    const stale = carried.find((c) => c.lineName === "Legal & professional")!;
    expect(stale.status).toBe("stale");
    expect(stale.roundsOpen).toBe(2);
    expect(stale.escalate).toBe(true);

    const round3 = carried.find((c) => c.lineName === "Brand & PR")!;
    expect(round3.status).toBe("still_open");
    expect(round3.roundsOpen).toBe(3);
    expect(round3.escalate).toBe(true);
    expect(round3.detail).toMatch(/process problem/i);

    const round2 = carried.find((c) => c.lineName === "Conferences")!;
    expect(round2.status).toBe("still_open");
    expect(round2.roundsOpen).toBe(2);
    expect(round2.escalate).toBe(false);
  });
});

describe("buildMetricBridge & 15% residual auto-lowering guard", () => {
  it("auto-lowers thresholds when residual exceeds 15% of net movement and still ties exactly", () => {
    const linesA: BudgetLine[] = [
      { id: "R1", department: "Revenue", name: "Subscriptions", kind: "revenue", amount: 50_000_000 },
      { id: "E1", department: "Engineering", name: "Salaries", kind: "opex", amount: 10_000_000 },
      { id: "E2", department: "Sales", name: "Salaries", kind: "opex", amount: 8_000_000 },
      { id: "E3", department: "Marketing", name: "Paid media", kind: "opex", amount: 6_000_000 },
      { id: "E4", department: "Product", name: "Salaries", kind: "opex", amount: 5_000_000 },
      { id: "E5", department: "G&A", name: "Finance", kind: "opex", amount: 5_000_000 },
      { id: "E6", department: "COGS", name: "Support", kind: "cogs", amount: 6_000_000 },
    ];
    // Total expense budget = $40M -> 0.5% absolute bar = $200,000; 10% relative bar
    // Give 4 lines movements below both bars ($120k, $110k, $100k, $90k -> 1.2%-2.2% and < $200k)
    // Total net movement = -$420k, initial residual = 100% > 15% -> guard MUST trigger!
    const linesB: BudgetLine[] = [
      { id: "R1", department: "Revenue", name: "Subscriptions", kind: "revenue", amount: 50_000_000 },
      { id: "E1", department: "Engineering", name: "Salaries", kind: "opex", amount: 10_120_000 },
      { id: "E2", department: "Sales", name: "Salaries", kind: "opex", amount: 8_110_000 },
      { id: "E3", department: "Marketing", name: "Paid media", kind: "opex", amount: 6_100_000 },
      { id: "E4", department: "Product", name: "Salaries", kind: "opex", amount: 5_090_000 },
      { id: "E5", department: "G&A", name: "Finance", kind: "opex", amount: 5_000_000 },
      { id: "E6", department: "COGS", name: "Support", kind: "cogs", amount: 6_000_000 },
    ];

    const input: BudgetDigestInput = {
      versionA: { versionName: "v1", asOfDate: "2026-10-01", lines: linesA },
      versionB: { versionName: "v2", asOfDate: "2026-10-15", lines: linesB },
      keyMetric: "EBITDA",
      attributions: [],
    };

    const digest = buildBudgetChangeDigest(input);
    expect(digest.residualGuardTriggered).toBe(true);
    expect(digest.residualShare).toBeLessThanOrEqual(0.15 + 1e-9);
    expect(digest.effectiveRelativeThreshold).toBeLessThan(0.10);
    expect(digest.effectiveAbsoluteThreshold).toBeLessThan(200_000);
    expect(digest.materialDrivers.length).toBeGreaterThanOrEqual(3);
    expect(digest.bridgeTiesExactly).toBe(true);
    expect(digest.bridgeTieError).toBeLessThanOrEqual(1e-6);

    // Compare against positional baseline which disables the residual guard
    const positional = buildPositionalDiffBaseline(input);
    expect(positional.residualGuardTriggered).toBe(false);
    expect(positional.residualShare).toBeGreaterThan(0.15);
  });

  it("includes flat/unchanged departments in departmentTable and sorts by absolute delta", () => {
    const input = buildDefaultBudgetDigestInput();
    const alignment = alignBudgetVersions(input.versionA, input.versionB, input.keyMetric);
    const attributionMap = evaluateAttributions(alignment.pairs, input.attributions);
    const bridge = buildMetricBridge({
      keyMetric: input.keyMetric,
      versionA: input.versionA,
      versionB: input.versionB,
      alignment,
      attributionMap,
    });

    const flatDepts = bridge.departmentTable.filter((d) => d.direction === "flat");
    expect(flatDepts.map((d) => d.department)).toEqual(
      expect.arrayContaining(["COGS", "Revenue"])
    );
    const downDepts = bridge.departmentTable.filter((d) => d.direction === "down");
    expect(downDepts.map((d) => d.department)).toContain("Marketing");

    for (let i = 1; i < bridge.departmentTable.length; i++) {
      expect(Math.abs(bridge.departmentTable[i - 1].delta)).toBeGreaterThanOrEqual(
        Math.abs(bridge.departmentTable[i].delta)
      );
    }
  });
});

describe("Default FY27 v3 -> v4 fixture, 5-block markdown, and baselines", () => {
  it("ties EBITDA from $10,050,000 (20.9%) to $9,378,000 (19.5%) with exact -$672,000 net movement", () => {
    const input = buildDefaultBudgetDigestInput();
    const report = buildBudgetChangeDigest(input);

    expect(report.revenueA).toBe(48_090_000);
    expect(report.revenueB).toBe(48_090_000);
    expect(report.metricA).toBe(10_050_000);
    expect(report.metricB).toBe(9_378_000);
    expect(report.netMovement).toBe(-672_000);
    expect(Number((report.marginA! * 100).toFixed(1))).toBe(20.9);
    expect(Number((report.marginB! * 100).toFixed(1))).toBe(19.5);
    expect(Number(report.marginDeltaPts!.toFixed(1))).toBe(-1.4);

    expect(report.bridgeTiesExactly).toBe(true);
    expect(report.bridgeTieError).toBe(0);
    expect(report.alignment.restructureStop).toBe(false);
    expect(report.noAttributionSourceSupplied).toBe(false);

    // Structural & proposed renames isolated cleanly
    expect(report.structuralRenames.some((r) => r.lineA?.id === "GL-6200")).toBe(true);
    expect(
      report.proposedRenames.some(
        (r) => r.lineA?.name === "Design tools" && r.lineB?.name === "Figma & design tooling"
      )
    ).toBe(true);
    // Cloud hosting rename is NOT a fake material delta
    expect(report.materialDrivers.some((d) => d.lineName.includes("Cloud"))).toBe(false);

    // Tier-3 normalized match exercised
    const tePair = report.alignment.pairs.find((p) => p.canonicalName === "Travel & Entertainment");
    expect(tePair?.tier).toBe("tier3_normalized_name");

    // Material drivers ranked by abs(metricImpact)
    expect(report.materialDrivers[0].lineName).toBe("Engineering salaries & benefits");
    expect(report.materialDrivers[0].metricImpact).toBe(-420_000);
    expect(report.materialDrivers[0].owner).toBe("Sarah Chen");
    expect(report.materialDrivers[1].lineName).toBe("Sales commission");
    expect(report.materialDrivers[1].metricImpact).toBe(-192_000);
    expect(report.materialDrivers[1].owner).toBe("David Park");

    // All 4 rejection codes present across the fixture
    const allRejectionCodes = new Set(
      report.materialDrivers.flatMap((d) => d.rejectedSources.map((r) => r.rejectionCode))
    );
    expect(allRejectionCodes.has("proximity_only")).toBe(true);
    expect(allRejectionCodes.has("department_not_person")).toBe(true);
    expect(allRejectionCodes.has("restatement")).toBe(true);
    expect(allRejectionCodes.has("prior_round_carryover")).toBe(true);

    // Unexplained list catches Legal (-$45K), User research (-$32K, unowned), Events (-$15K, owner_without_reason)
    const legal = report.unexplainedList.find((d) => d.lineName === "Legal & professional");
    expect(legal?.attributionStatus).toBe("unexplained");
    expect(legal?.metricImpact).toBe(-45_000);

    const research = report.unexplainedList.find((d) => d.lineName === "User research & analytics");
    expect(research?.attributionStatus).toBe("unowned");
    expect(research?.metricImpact).toBe(-32_000);

    const events = report.unexplainedList.find((d) => d.lineName === "Events & sponsorships");
    expect(events?.attributionStatus).toBe("owner_without_reason");
    expect(events?.owner).toBe("Elena Morales");
    expect(events?.metricImpact).toBe(-15_000);

    expect(report.unexplainedList).toHaveLength(3);
    expect(report.unexplainedTotalAbs).toBe(92_000);

    // Open items carry-forward: 1 resolved, 1 stale (escalated), 1 still_open
    expect(report.openItems.find((i) => i.lineName === "Contractors")?.status).toBe("resolved");
    const staleLegal = report.openItems.find((i) => i.lineName === "Legal & professional");
    expect(staleLegal?.status).toBe("stale");
    expect(staleLegal?.roundsOpen).toBe(3);
    expect(staleLegal?.escalate).toBe(true);
    const openBrand = report.openItems.find((i) => i.lineName === "Brand & PR agency");
    expect(openBrand?.status).toBe("still_open");
    expect(openBrand?.roundsOpen).toBe(2);
    expect(openBrand?.escalate).toBe(false);

    // 5-block output template structure in exact order
    const md = report.markdown;
    const i1 = md.indexOf("## 1. Headline");
    const i2 = md.indexOf("## 2. Alignment & Bridge");
    const i3 = md.indexOf("## 3. Department Table");
    const i4 = md.indexOf("## 4. Unexplained List");
    const i5 = md.indexOf("## 5. Open Items");
    expect(i1).toBeGreaterThanOrEqual(0);
    expect(i2).toBeGreaterThan(i1);
    expect(i3).toBeGreaterThan(i2);
    expect(i4).toBeGreaterThan(i3);
    expect(i5).toBeGreaterThan(i4);
    expect(md).toContain("Elena Morales changed this; no reason given");
    expect(md).toContain("Reason stated; no one attached to it");
    expect(md).toContain("| COGS |");
    expect(md).toContain("–");
  });

  it("handles no-attribution-log preset and first-run open items block cleanly", () => {
    const input = buildNoLogBudgetDigestInput();
    const report = buildBudgetChangeDigest(input);

    expect(report.noAttributionSourceSupplied).toBe(true);
    expect(report.unexplainedList.length).toBe(report.materialDrivers.length);
    expect(report.markdown).toContain("No attribution source was supplied");
    expect(report.markdown).toContain("First run — no prior items to carry forward.");
  });

  it("prints clean empty unexplained message when every material change is attributed", () => {
    const input: BudgetDigestInput = {
      versionA: {
        versionName: "v1",
        asOfDate: "2026-11-01",
        lines: [
          { id: "R1", department: "Revenue", name: "ARR", kind: "revenue", amount: 10_000_000 },
          { id: "E1", department: "Engineering", name: "Salaries", kind: "opex", amount: 4_000_000 },
        ],
      },
      versionB: {
        versionName: "v2",
        asOfDate: "2026-11-08",
        lines: [
          { id: "R1", department: "Revenue", name: "ARR", kind: "revenue", amount: 10_000_000 },
          { id: "E1", department: "Engineering", name: "Salaries", kind: "opex", amount: 4_500_000 },
        ],
      },
      keyMetric: "EBITDA",
      attributions: [
        {
          id: "a1",
          sourceType: "change_log",
          targetLineId: "E1",
          owner: "Sarah Chen",
          reason: "Three staff engineers hired for Q1 enterprise launch",
          sourceRef: "Change log row 1",
        },
      ],
    };

    const report = buildBudgetChangeDigest(input);
    expect(report.unexplainedList).toHaveLength(0);
    expect(formatBudgetDigestMarkdown(report)).toContain(
      "Every material change is attributed to an owner and a stated reason."
    );
  });

  it("exposes all 3 presets in DIGEST_FIXTURE_PRESETS", () => {
    expect(DIGEST_FIXTURE_PRESETS.map((p) => p.id)).toEqual([
      "fy27-v3-v4",
      "restructure-stop",
      "no-attribution-log",
    ]);
    for (const preset of DIGEST_FIXTURE_PRESETS) {
      const report = buildBudgetChangeDigest(preset.build());
      expect(report.bridgeTiesExactly).toBe(true);
    }
  });

  it("demonstrates how positional and permissive baselines fail where TieCheck succeeds", () => {
    const defaultInput = buildDefaultBudgetDigestInput();
    const tiecheck = buildBudgetChangeDigest(defaultInput);
    const positional = buildPositionalDiffBaseline(defaultInput);
    const permissive = buildPermissiveAttributionBaseline(defaultInput);

    // Positional baseline explodes on shuffled rows and renames (creates fake add+remove pairs)
    expect(positional.structuralRenames).toHaveLength(0);
    expect(positional.alignment.addedCount + positional.alignment.removedCount).toBeGreaterThan(
      tiecheck.alignment.addedCount + tiecheck.alignment.removedCount
    );
    // Positional baseline never triggers restructure stop even on restructure fixture
    const restructurePositional = buildPositionalDiffBaseline(buildRestructureBudgetDigestInput());
    expect(restructurePositional.alignment.restructureStop).toBe(false);

    // Permissive baseline falsely attributes all 3 unexplained lines, hiding $92K of unexplained spend
    expect(tiecheck.unexplainedList).toHaveLength(3);
    expect(permissive.unexplainedList).toHaveLength(0);
    expect(permissive.proposedRenames).toHaveLength(0);
  });
});

describe("MCP tool contract", () => {
  it("defines 3 TieCheck MCP tools aligned with real Aleph MCP tools", () => {
    expect(TIECHECK_MCP_TOOLS).toHaveLength(3);
    const map = new Map(TIECHECK_MCP_TOOLS.map((t) => [t.name, t.alignsWithAlephTool]));
    expect(map.get("tiecheck_audit_workbook")).toBe("evaluate_aleph_function");
    expect(map.get("tiecheck_diff_budgets")).toBe("compare_spreadsheet_versions");
    expect(map.get("tiecheck_run_evals")).toBe("run_checks");
  });

  it("handles initialize, tools/list, tools/call, and JSON-RPC error cases", () => {
    const handler = createMcpHandler({
      audit: () => ({ verdict: "dont_send", findings: 5 }),
      diff: () => ({ netMovement: -672_000, bridgeTiesExactly: true }),
      evals: () => ({ totalCases: 48, passRate: 1 }),
    });

    const init = handler({ jsonrpc: "2.0", id: 1, method: "initialize" }) as {
      result: { serverInfo: { name: string } };
    };
    expect(init.result.serverInfo.name).toBe("tiecheck-mcp");

    const list = handler({ jsonrpc: "2.0", id: 2, method: "tools/list" }) as {
      result: { tools: Array<{ name: string; alignsWithAlephTool: string }> };
    };
    expect(list.result.tools).toHaveLength(3);

    const diffCall = handler({
      jsonrpc: "2.0",
      id: "diff-1",
      method: "tools/call",
      params: { name: "tiecheck_diff_budgets", arguments: { presetId: "fy27-v3-v4" } },
    }) as {
      result: { isError: boolean; structuredContent: { netMovement: number } };
    };
    expect(diffCall.result.isError).toBe(false);
    expect(diffCall.result.structuredContent.netMovement).toBe(-672_000);

    const auditCall = handler({
      jsonrpc: "2.0",
      id: "audit-1",
      method: "tools/call",
      params: { name: "tiecheck_audit_workbook" },
    }) as {
      result: { structuredContent: { verdict: string } };
    };
    expect(auditCall.result.structuredContent.verdict).toBe("dont_send");

    const evalsCall = handler({
      jsonrpc: "2.0",
      id: "evals-1",
      method: "tools/call",
      params: { name: "tiecheck_run_evals" },
    }) as {
      result: { structuredContent: { totalCases: number } };
    };
    expect(evalsCall.result.structuredContent.totalCases).toBe(48);

    const unknownTool = handler({
      jsonrpc: "2.0",
      id: 99,
      method: "tools/call",
      params: { name: "nonexistent_tool" },
    }) as { error: { code: number } };
    expect(unknownTool.error.code).toBe(-32602);

    const unknownMethod = handler({
      jsonrpc: "2.0",
      id: 100,
      method: "resources/unknown",
    }) as { error: { code: number } };
    expect(unknownMethod.error.code).toBe(-32601);
  });
});
