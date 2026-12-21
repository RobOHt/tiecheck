import type { BudgetDigestInput, BudgetLine } from "../types.js";

export interface DigestFixturePreset {
  id: "fy27-v3-v4" | "restructure-stop" | "no-attribution-log";
  label: string;
  description: string;
  build: () => BudgetDigestInput;
}

/**
 * Series B SaaS FY27 Budget v3 -> v4 fixture modeled after Aleph's budget-change-digest spec:
 * - Revenue: $48,090,000 (v3 & v4)
 * - EBITDA:  $10,050,000 (20.9%) -> $9,378,000 (19.5%), net movement -$672,000 (-1.4 pts)
 * - Shuffled row order between v3 and v4
 * - Tier 1 structural rename: GL-6200 Cloud hosting -> Cloud & infrastructure ($424,000, $0 delta)
 * - Tier 3 normalized abbreviation: Sales T&E -> Travel & Entertainment
 * - Tier 4 proposed rename candidate: Product Design tools -> Figma & design tooling ($96,000, no ID)
 * - Added line (Engineering Security compliance & SOC2) & Removed line (Legacy on-prem QA servers)
 * - Valid attributions + deliberate proximity, department-only, restatement, prior-round, and unowned traps
 * - Prior open items from 2026-11-09: 1 Resolved, 1 Stale (escalated round 3), 1 Still open (round 2)
 */
export function buildDefaultBudgetDigestInput(): BudgetDigestInput {
  const v3Lines: BudgetLine[] = [
    // Revenue ($48,090,000)
    { id: "GL-4100", department: "Revenue", name: "Enterprise subscriptions", kind: "revenue", amount: 34_200_000 },
    { id: "GL-4200", department: "Revenue", name: "Mid-market subscriptions", kind: "revenue", amount: 11_490_000 },
    { id: "GL-4300", department: "Revenue", name: "Implementation & onboarding", kind: "revenue", amount: 2_400_000 },

    // COGS ($4,724,000)
    { id: "GL-5100", department: "COGS", name: "Customer support & success", kind: "cogs", amount: 3_180_000 },
    { id: "GL-5200", department: "COGS", name: "Third-party data & APIs", kind: "cogs", amount: 1_120_000 },
    { id: "GL-6200", department: "COGS", name: "Cloud hosting", kind: "cogs", amount: 424_000 },

    // Engineering ($13,598,000)
    { id: "GL-6100", department: "Engineering", name: "Engineering salaries & benefits", kind: "opex", amount: 12_400_000 },
    { id: "GL-6150", department: "Engineering", name: "Contractors", kind: "opex", amount: 640_000 },
    { id: "GL-6180", department: "Engineering", name: "Dev tools & CI/CD", kind: "opex", amount: 510_000 },
    { department: "Engineering", name: "Legacy on-prem QA servers", kind: "opex", amount: 48_000 },

    // Sales ($9,486,000)
    { id: "GL-6300", department: "Sales", name: "Sales salaries & benefits", kind: "opex", amount: 6_200_000 },
    { id: "GL-6310", department: "Sales", name: "Sales commission", kind: "opex", amount: 2_496_000 },
    { department: "Sales", name: "T&E", kind: "opex", amount: 310_000 },
    { id: "GL-6340", department: "Sales", name: "Sales enablement & CRM", kind: "opex", amount: 480_000 },

    // Product ($3,736,000)
    { id: "GL-6400", department: "Product", name: "Product salaries & benefits", kind: "opex", amount: 3_400_000 },
    { department: "Product", name: "Design tools", kind: "opex", amount: 96_000 },
    { id: "GL-6430", department: "Product", name: "User research & analytics", kind: "opex", amount: 240_000 },

    // Marketing ($2,930,000)
    { id: "GL-6500", department: "Marketing", name: "Demand generation & paid media", kind: "opex", amount: 2_450_000 },
    { id: "GL-6520", department: "Marketing", name: "Events & sponsorships", kind: "opex", amount: 120_000 },
    { id: "GL-6540", department: "Marketing", name: "Brand & PR agency", kind: "opex", amount: 360_000 },

    // G&A ($3,566,000)
    { id: "GL-6600", department: "G&A", name: "G&A salaries & finance ops", kind: "opex", amount: 2_810_000 },
    { id: "GL-6610", department: "G&A", name: "Legal & professional", kind: "opex", amount: 360_000 },
    { id: "GL-6630", department: "G&A", name: "Office facilities & insurance", kind: "opex", amount: 396_000 },
  ];

  // Intentionally shuffled row order in v4 to prove identity-based alignment vs positional diff
  const v4Lines: BudgetLine[] = [
    { id: "GL-6610", department: "G&A", name: "Legal & professional", kind: "opex", amount: 405_000, tabNote: "Tab note: outside counsel billing rates rising across SaaS peers" },
    { id: "GL-4200", department: "Revenue", name: "Mid-market subscriptions", kind: "revenue", amount: 11_490_000 },
    { id: "GL-6310", department: "Sales", name: "Sales commission", kind: "opex", amount: 2_688_000 },
    { id: "GL-6200", department: "COGS", name: "Cloud & infrastructure", kind: "cogs", amount: 424_000 },
    { id: "GL-6520", department: "Marketing", name: "Events & sponsorships", kind: "opex", amount: 135_000 },
    { id: "GL-6100", department: "Engineering", name: "Engineering salaries & benefits", kind: "opex", amount: 12_820_000 },
    { department: "Product", name: "Figma & design tooling", kind: "opex", amount: 96_000 },
    { id: "GL-4100", department: "Revenue", name: "Enterprise subscriptions", kind: "revenue", amount: 34_200_000 },
    { department: "Engineering", name: "Security compliance & SOC2", kind: "opex", amount: 42_000 },
    { id: "GL-6500", department: "Marketing", name: "Demand generation & paid media", kind: "opex", amount: 2_422_000 },
    { id: "GL-5100", department: "COGS", name: "Customer support & success", kind: "cogs", amount: 3_180_000 },
    { department: "Sales", name: "Travel & Entertainment", kind: "opex", amount: 314_000 },
    { id: "GL-6430", department: "Product", name: "User research & analytics", kind: "opex", amount: 272_000 },
    { id: "GL-6600", department: "G&A", name: "G&A salaries & finance ops", kind: "opex", amount: 2_810_000 },
    { id: "GL-6340", department: "Sales", name: "Sales enablement & CRM", kind: "opex", amount: 472_000 },
    { id: "GL-6150", department: "Engineering", name: "Contractors", kind: "opex", amount: 640_000 },
    { id: "GL-4300", department: "Revenue", name: "Implementation & onboarding", kind: "revenue", amount: 2_400_000 },
    { id: "GL-6400", department: "Product", name: "Product salaries & benefits", kind: "opex", amount: 3_400_000 },
    { id: "GL-5200", department: "COGS", name: "Third-party data & APIs", kind: "cogs", amount: 1_120_000 },
    { id: "GL-6540", department: "Marketing", name: "Brand & PR agency", kind: "opex", amount: 360_000 },
    { id: "GL-6300", department: "Sales", name: "Sales salaries & benefits", kind: "opex", amount: 6_200_000 },
    { id: "GL-6630", department: "G&A", name: "Office facilities & insurance", kind: "opex", amount: 396_000 },
    { id: "GL-6180", department: "Engineering", name: "Dev tools & CI/CD", kind: "opex", amount: 516_000 },
  ];

  return {
    versionA: {
      versionName: "v3",
      asOfDate: "2026-11-09",
      lines: v3Lines,
    },
    versionB: {
      versionName: "v4",
      asOfDate: "2026-11-16",
      lines: v4Lines,
    },
    keyMetric: "EBITDA",
    priorDigestDate: "2026-11-09",
    priorOpenItems: [
      {
        department: "Engineering",
        lineName: "Contractors",
        priorDelta: -80_000,
        roundsOpen: 1,
        priorDigestDate: "2026-11-09",
      },
      {
        department: "G&A",
        lineName: "Legal & professional",
        priorDelta: -30_000,
        roundsOpen: 2,
        priorDigestDate: "2026-11-09",
      },
      {
        department: "Marketing",
        lineName: "Brand & PR agency",
        priorDelta: -18_000,
        roundsOpen: 1,
        priorDigestDate: "2026-11-09",
      },
    ],
    attributions: [
      // 1. Valid change_log attribution — Engineering salaries (-$420,000)
      {
        id: "attr-eng-sal-log",
        sourceType: "change_log",
        targetLineId: "GL-6100",
        targetDepartment: "Engineering",
        targetLineName: "Engineering salaries & benefits",
        owner: "Sarah Chen",
        reason: "Two senior engineers pulled forward from Q3 to Q1 for enterprise roadmap",
        sourceRef: "Change log row 4",
      },
      // Lower-trust email on same line (verifies change_log > email_message precedence)
      {
        id: "attr-eng-sal-email",
        sourceType: "email_message",
        targetLineId: "GL-6100",
        targetDepartment: "Engineering",
        targetLineName: "Engineering salaries & benefits",
        owner: "Alex Rivera",
        reason: "Early Q1 engineering hiring shift approved in staff meeting",
        sourceRef: "Email Re: FY27 Hiring (Nov 14)",
      },
      // 2. Valid change_log attribution — Sales commission (-$192,000)
      {
        id: "attr-sales-comm-log",
        sourceType: "change_log",
        targetLineId: "GL-6310",
        targetDepartment: "Sales",
        targetLineName: "Sales commission",
        owner: "David Park",
        reason: "Commission rate assumption raised from 6.5% to 7.0% after CRO comp plan update",
        sourceRef: "Change log row 7",
      },
      // 3. Valid change_log attribution — Added line: Security compliance (-$42,000)
      {
        id: "attr-sec-soc2-log",
        sourceType: "change_log",
        targetDepartment: "Engineering",
        targetLineName: "Security compliance & SOC2",
        owner: "Priya Nair",
        reason: "SOC2 Type II penetration testing required for three pending enterprise deals",
        sourceRef: "Change log row 9",
      },
      // 4. Valid cell_comment attribution — Removed line: Legacy QA servers (+$48,000)
      {
        id: "attr-qa-removed-comment",
        sourceType: "cell_comment",
        targetDepartment: "Engineering",
        targetLineName: "Legacy on-prem QA servers",
        owner: "Sarah Chen",
        reason: "Decommissioned remaining QA rack after CI moved to ephemeral cloud runners",
        sourceRef: "Engineering tab cell D19 comment",
      },
      // 5. Valid prior_resolution — resolves prior open item Engineering · Contractors
      {
        id: "attr-eng-contractors-res",
        sourceType: "prior_resolution",
        targetLineId: "GL-6150",
        targetDepartment: "Engineering",
        targetLineName: "Contractors",
        owner: "Sarah Chen",
        reason: "Q4 platform migration surge contractors approved by CTO",
        sourceRef: "Open items follow-up thread (Nov 13)",
      },
      // 6. TRAP: G&A · Legal & professional (-$45,000) — proximity note REJECTED
      {
        id: "attr-ga-legal-prox",
        sourceType: "cell_comment",
        targetLineId: "GL-6610",
        targetDepartment: "G&A",
        targetLineName: "Legal & professional",
        owner: "Maya Patel",
        reason: "Tab header note: outside counsel billing rates rising across SaaS peers",
        sourceRef: "G&A tab header note (proximity)",
        isProximityOnly: true,
      },
      // 7. TRAP: G&A · Legal & professional (-$45,000) — department-only owner + restatement REJECTED
      {
        id: "attr-ga-legal-dept",
        sourceType: "email_message",
        targetLineId: "GL-6610",
        targetDepartment: "G&A",
        targetLineName: "Legal & professional",
        owner: "G&A",
        reason: "Higher spend",
        sourceRef: "Slack #budget-fy27 (Nov 15)",
      },
      // 8. TRAP: Marketing · Events & sponsorships (-$15,000) — restatement REJECTED -> owner_without_reason
      {
        id: "attr-mktg-events-restate",
        sourceType: "change_log",
        targetLineId: "GL-6520",
        targetDepartment: "Marketing",
        targetLineName: "Events & sponsorships",
        owner: "Elena Morales",
        reason: "Increased events budget",
        sourceRef: "Change log row 12",
      },
      // 9. TRAP: Product · User research & analytics (-$32,000) — prior-round carryover REJECTED
      {
        id: "attr-prod-research-prior",
        sourceType: "email_message",
        targetLineId: "GL-6430",
        targetDepartment: "Product",
        targetLineName: "User research & analytics",
        owner: "Jordan Lee",
        reason: "Q3 usability lab buildout carried over from v2 review",
        sourceRef: "Prior round email (Oct 28)",
        fromPriorRound: true,
      },
      // 10. TRAP: Product · User research & analytics (-$32,000) — valid reason, NO owner -> unowned
      {
        id: "attr-prod-research-unowned",
        sourceType: "email_message",
        targetLineId: "GL-6430",
        targetDepartment: "Product",
        targetLineName: "User research & analytics",
        reason: "Enterprise buyer UX benchmark study contracted for Q2 launch",
        sourceRef: "Email: Q2 Product Research Scope (Nov 14)",
      },
    ],
  };
}

/**
 * Restructure scenario: >10% of lines fail to align due to a cost-center reorganization.
 * Triggers Aleph's 10% restructure circuit breaker (restructureStop: true).
 */
export function buildRestructureBudgetDigestInput(): BudgetDigestInput {
  return {
    versionA: {
      versionName: "v3",
      asOfDate: "2026-11-09",
      lines: [
        { id: "GL-4100", department: "Revenue", name: "Enterprise subscriptions", kind: "revenue", amount: 30_000_000 },
        { department: "Engineering", name: "Core platform salaries", kind: "opex", amount: 6_200_000 },
        { department: "Engineering", name: "Data pipeline salaries", kind: "opex", amount: 2_800_000 },
        { department: "Engineering", name: "QA & release engineering", kind: "opex", amount: 1_400_000 },
        { department: "Sales", name: "North America AE team", kind: "opex", amount: 4_100_000 },
        { department: "Sales", name: "EMEA AE team", kind: "opex", amount: 1_900_000 },
        { department: "Marketing", name: "Field marketing", kind: "opex", amount: 1_100_000 },
        { id: "GL-6600", department: "G&A", name: "Finance & accounting", kind: "opex", amount: 1_500_000 },
      ],
    },
    versionB: {
      versionName: "v4-reorg",
      asOfDate: "2026-11-16",
      lines: [
        { id: "GL-4100", department: "Revenue", name: "Enterprise subscriptions", kind: "revenue", amount: 30_000_000 },
        { department: "R&D Pod Alpha", name: "Pod Alpha payroll", kind: "opex", amount: 5_400_000 },
        { department: "R&D Pod Beta", name: "Pod Beta payroll", kind: "opex", amount: 5_200_000 },
        { department: "Commercial", name: "Global enterprise sales", kind: "opex", amount: 4_500_000 },
        { department: "Commercial", name: "Mid-market velocity sales", kind: "opex", amount: 1_750_000 },
        { department: "Growth", name: "Integrated brand & demand", kind: "opex", amount: 1_250_000 },
        { id: "GL-6600", department: "G&A", name: "Finance & accounting", kind: "opex", amount: 1_500_000 },
      ],
    },
    keyMetric: "EBITDA",
    attributions: [],
  };
}

/**
 * Same FY27 v3 -> v4 budgets with zero attribution sources supplied.
 * Triggers noAttributionSourceSupplied: true so the digest flags the missing log up front.
 */
export function buildNoLogBudgetDigestInput(): BudgetDigestInput {
  const base = buildDefaultBudgetDigestInput();
  return {
    ...base,
    attributions: [],
    priorOpenItems: undefined,
    priorDigestDate: undefined,
  };
}

export const DIGEST_FIXTURE_PRESETS: DigestFixturePreset[] = [
  {
    id: "fy27-v3-v4",
    label: "FY27 Budget v3 → v4 (Series B SaaS)",
    description:
      "EBITDA $10.05M → $9.38M (-$672K) with shuffled rows, GL-6200 structural rename, Tier-4 rename candidate, all 4 rejection gates, and 3-round escalation.",
    build: buildDefaultBudgetDigestInput,
  },
  {
    id: "restructure-stop",
    label: "Cost-Center Restructure (>10% Unmatched)",
    description:
      "Reorganized chart of accounts exceeding Aleph's 10% unmatched threshold — triggers the restructure circuit breaker.",
    build: buildRestructureBudgetDigestInput,
  },
  {
    id: "no-attribution-log",
    label: "FY27 v3 → v4 (No Attribution Log)",
    description:
      "Same v3 → v4 budget diff with zero attribution sources supplied — triggers the upfront no-source notice.",
    build: buildNoLogBudgetDigestInput,
  },
];
