import fs from "node:fs";
import path from "node:path";
import * as XLSX from "xlsx";
import { auditWorkbook } from "./sanity/auditor.js";
import { buildBudgetChangeDigest } from "./digest/digest.js";
import { buildDefaultBudgetDigestInput } from "./digest/fixtures.js";
import { runAllEvals } from "./evals/runner.js";
import {
  buildBrokenPlanWorkbook,
  buildCleanPlanWorkbook,
  buildValuesOnlyCsvWorkbook,
} from "./workbook/fixtures.js";
import {
  parseBudgetFile,
  parseWorkbookBuffer,
  serializeWorkbookToCsv,
  serializeWorkbookToXlsx,
} from "./workbook/parser.js";
import type { BudgetVersion } from "./types.js";

function writeBudgetXlsx(version: BudgetVersion, outPath: string): void {
  const rows = version.lines.map((line) => ({
    "Account ID": line.id ?? "",
    Department: line.department,
    "Line Item": line.name,
    Category: line.kind,
    Amount: line.amount,
    Comment: line.comment ?? "",
  }));
  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.json_to_sheet(rows);
  XLSX.utils.book_append_sheet(wb, ws, version.versionName);
  const buf = XLSX.write(wb, { type: "buffer", bookType: "xlsx" }) as Buffer;
  fs.writeFileSync(outPath, buf);
}

function generateFixtures(outDir: string): void {
  fs.mkdirSync(outDir, { recursive: true });

  const broken = buildBrokenPlanWorkbook();
  const clean = buildCleanPlanWorkbook();
  const csv = buildValuesOnlyCsvWorkbook();
  const digest = buildDefaultBudgetDigestInput();

  fs.writeFileSync(
    path.join(outDir, "SaaS_FY27_Operating_Plan_Broken.xlsx"),
    serializeWorkbookToXlsx(broken),
  );
  fs.writeFileSync(
    path.join(outDir, "SaaS_FY27_Operating_Plan_Clean.xlsx"),
    serializeWorkbookToXlsx(clean),
  );
  fs.writeFileSync(
    path.join(outDir, "Values_Only_Export.csv"),
    serializeWorkbookToCsv(csv, 0),
    "utf-8",
  );
  writeBudgetXlsx(digest.versionA, path.join(outDir, "FY27_Budget_v3.xlsx"));
  writeBudgetXlsx(digest.versionB, path.join(outDir, "FY27_Budget_v4.xlsx"));

  console.log(`Generated 5 real workbook fixtures in ${outDir}`);
}

function main(): void {
  const [cmd, ...args] = process.argv.slice(2);

  if (cmd === "generate-fixtures") {
    const outDir = args[0] ? path.resolve(args[0]) : path.resolve(process.cwd(), "fixtures");
    generateFixtures(outDir);
    return;
  }

  if (cmd === "audit") {
    const filePath = args[0];
    if (!filePath) {
      console.error("Usage: tsx src/cli.ts audit <file.xlsx|file.csv>");
      process.exit(1);
    }
    const buf = fs.readFileSync(filePath);
    const wb = parseWorkbookBuffer(new Uint8Array(buf), path.basename(filePath));
    const report = auditWorkbook(wb);
    console.log(report.markdown);
    return;
  }

  if (cmd === "diff") {
    const [fileA, fileB] = args;
    if (!fileA || !fileB) {
      console.error("Usage: tsx src/cli.ts diff <v1.xlsx|csv> <v2.xlsx|csv>");
      process.exit(1);
    }
    const vA = parseBudgetFile(new Uint8Array(fs.readFileSync(fileA)), path.basename(fileA), path.basename(fileA));
    const vB = parseBudgetFile(new Uint8Array(fs.readFileSync(fileB)), path.basename(fileB), path.basename(fileB));
    const report = buildBudgetChangeDigest({
      versionA: vA,
      versionB: vB,
      keyMetric: "EBITDA",
      attributions: [],
    });
    console.log(report.markdown);
    return;
  }

  if (cmd === "eval") {
    const summary = runAllEvals();
    console.log(`TieCheck Eval Suite (${summary.totalCases} cases, ${summary.durationMs}ms)`);
    for (const key of ["values_positional", "permissive_unverified", "tiecheck"] as const) {
      const m = summary.byMode[key];
      console.log(
        `  ${m.label.padEnd(26)} ${m.passed}/${summary.totalCases} (${(m.passRate * 100).toFixed(1)}%)  [Sanity ${m.sanityPassed}/${m.sanityTotal}, Digest ${m.digestPassed}/${m.digestTotal}]`,
      );
    }
    console.log(
      `  10x Invariance: sanity=${summary.invariance.sanityIdenticalRuns}/${summary.invariance.runs} (${summary.invariance.findingFingerprint}), digest=${summary.invariance.digestIdenticalRuns}/${summary.invariance.runs} (${summary.invariance.bridgeFingerprint}), exactTie=${summary.invariance.allBridgesTieToZero}`,
    );
    return;
  }

  console.log("TieCheck CLI commands: generate-fixtures | audit <file> | diff <v1> <v2> | eval");
}

main();
