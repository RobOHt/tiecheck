import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import type { ChangeEvent, DragEvent } from "react";
import {
  AlertTriangle,
  Check,
  CheckCircle2,
  Copy,
  Download,
  Eye,
  EyeOff,
  FileSpreadsheet,
  Info,
  OctagonAlert,
  ShieldAlert,
  ShieldCheck,
  Upload,
  XCircle,
} from "lucide-react";
import type {
  CellProvenance,
  CellRecord,
  CellValue,
  SanityCategory,
  SanityFinding,
  SanitySeverity,
  SheetModel,
  WorkbookModel,
} from "@core/types";
import {
  indexToCol,
  parseCsvText,
  parseWorkbookBuffer,
  serializeWorkbookToXlsx,
} from "@core/workbook/parser";
import { evaluateWorkbook } from "@core/workbook/evaluator";
import { SANITY_FIXTURE_PRESETS } from "@core/workbook/fixtures";
import { auditWorkbook } from "@core/sanity/auditor";

type GridViewMode = "computed" | "cached" | "formula";

const SANITY_CATEGORIES: SanityCategory[] = [
  "Formula integrity",
  "Buried hardcodes",
  "Ties & totals",
  "Cross-tab consistency",
  "Hygiene",
];

function colLettersToIndex(letters: string): number {
  let idx = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i += 1) {
    idx = idx * 26 + (upper.charCodeAt(i) - 64);
  }
  return idx;
}

function parseSingleAddress(addr: string): { col: number; row: number } | null {
  const m = /^([A-Za-z]+)(\d+)$/.exec(addr.trim());
  if (!m) return null;
  return { col: colLettersToIndex(m[1]), row: Number.parseInt(m[2], 10) };
}

function expandCellAddresses(cellSpec: string): string[] {
  const out: string[] = [];
  const parts = cellSpec.split(/[,;\s]+/).filter(Boolean);
  for (const part of parts) {
    const clean = part.replace(/\$/g, "").toUpperCase();
    if (clean.includes(":")) {
      const [startStr, endStr] = clean.split(":");
      const start = parseSingleAddress(startStr ?? "");
      const end = parseSingleAddress(endStr ?? "");
      if (start && end) {
        const rMin = Math.min(start.row, end.row);
        const rMax = Math.max(start.row, end.row);
        const cMin = Math.min(start.col, end.col);
        const cMax = Math.max(start.col, end.col);
        for (let r = rMin; r <= rMax; r += 1) {
          for (let c = cMin; c <= cMax; c += 1) {
            out.push(`${indexToCol(c)}${r}`);
          }
        }
      }
    } else if (/^[A-Z]+\d+$/.test(clean)) {
      out.push(clean);
    }
  }
  return out;
}

function formatDollarNumber(num: number, decimals = 0): string {
  const abs = Math.abs(num);
  const formatted = abs.toLocaleString("en-US", {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });
  if (num < -1e-9) return `$(${formatted})`;
  return `$${formatted}`;
}

function formatNumberByFormat(num: number, numberFormat?: string): string {
  if (!Number.isFinite(num)) return String(num);
  const fmt = numberFormat ?? "";
  if (fmt.includes("%")) {
    const pct = num * 100;
    return `${pct.toFixed(1)}%`;
  }
  if (fmt.includes("$")) {
    const hasCents = /\.00/.test(fmt);
    return formatDollarNumber(num, hasCents ? 2 : 0);
  }
  if (/0\.0x|x"?$/i.test(fmt)) {
    return `${num.toFixed(1)}x`;
  }
  if (Math.abs(num) >= 1000 && Number.isInteger(Math.round(num * 100) / 100)) {
    const isInt = Math.abs(num - Math.round(num)) < 1e-6;
    const abs = Math.abs(num).toLocaleString("en-US", {
      minimumFractionDigits: isInt ? 0 : 1,
      maximumFractionDigits: isInt ? 0 : 2,
    });
    return num < -1e-9 ? `(${abs})` : abs;
  }
  if (Math.abs(num - Math.round(num)) < 1e-6) {
    const abs = Math.abs(Math.round(num)).toLocaleString("en-US");
    return num < -1e-9 ? `(${abs})` : abs;
  }
  const abs = Math.abs(num).toLocaleString("en-US", {
    minimumFractionDigits: 1,
    maximumFractionDigits: 2,
  });
  return num < -1e-9 ? `(${abs})` : abs;
}

function formatCellValue(value: CellValue | undefined, numberFormat?: string): string {
  if (value === null || value === undefined || value === "") return "";
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (typeof value === "number") return formatNumberByFormat(value, numberFormat);
  return value;
}

function valuesDiffer(a: CellValue | undefined, b: CellValue | undefined): boolean {
  if (a === undefined || b === undefined) return false;
  if (a === null || b === null) return a !== b;
  if (typeof a === "number" && typeof b === "number") {
    return Math.abs(a - b) > 1e-6;
  }
  return String(a) !== String(b);
}

function resolveProvenance(cell: CellRecord | undefined): CellProvenance {
  if (!cell) return "empty";
  if (cell.provenance) return cell.provenance;
  if (cell.error) return "error";
  if (cell.formula) {
    return cell.formula.includes("!") ? "formula_cross_tab" : "formula_same_tab";
  }
  if (typeof cell.cachedValue === "number" || typeof cell.computedValue === "number") {
    return "input";
  }
  if (typeof cell.cachedValue === "string" && cell.cachedValue.trim().length > 0) {
    return "label";
  }
  return "empty";
}

function provenanceLabel(prov: CellProvenance): string {
  switch (prov) {
    case "input":
      return "Hardcoded Input (Blue)";
    case "formula_same_tab":
      return "Same-Tab Formula (Black)";
    case "formula_cross_tab":
      return "Cross-Tab Formula (Green)";
    case "error":
      return "Formula Error (Red)";
    case "label":
      return "Text Label";
    default:
      return "Empty Cell";
  }
}

async function copyTextToClipboard(text: string): Promise<boolean> {
  try {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      await navigator.clipboard.writeText(text);
      return true;
    }
  } catch {
    // fall through to textarea fallback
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

function getPresetLabel(preset: { label?: string; name?: string }): string {
  return preset.label ?? preset.name ?? "";
}

function getPresetHint(preset: { subtitle?: string; description?: string } | undefined): string {
  return preset?.subtitle ?? preset?.description ?? "";
}

function loadPresetWorkbook(presetIndex: number): WorkbookModel {
  const preset = SANITY_FIXTURE_PRESETS[presetIndex] ?? SANITY_FIXTURE_PRESETS[0];
  return evaluateWorkbook(preset.build());
}

export function SanityWorkbench() {
  const [activePresetId, setActivePresetId] = useState<string>(
    () => SANITY_FIXTURE_PRESETS[0]?.id ?? "broken"
  );
  const [workbook, setWorkbook] = useState<WorkbookModel>(() => loadPresetWorkbook(0));
  const [uploadError, setUploadError] = useState<string | null>(null);
  const [isDragging, setIsDragging] = useState<boolean>(false);

  const [activeSheetName, setActiveSheetName] = useState<string>(
    () => workbook.sheets[0]?.name ?? ""
  );
  const [viewMode, setViewMode] = useState<GridViewMode>("computed");
  const [showHiddenRows, setShowHiddenRows] = useState<boolean>(true);
  const [selectedCell, setSelectedCell] = useState<{ sheet: string; address: string } | null>(null);
  const [flashCellKey, setFlashCellKey] = useState<string | null>(null);

  const [severityFilter, setSeverityFilter] = useState<"all" | SanitySeverity>("all");
  const [categoryFilter, setCategoryFilter] = useState<"all" | SanityCategory>("all");
  const [activeFindingId, setActiveFindingId] = useState<string | null>(null);
  const [copiedMarkdown, setCopiedMarkdown] = useState<boolean>(false);

  const cellRefs = useRef<Record<string, HTMLTableCellElement | null>>({});

  const report = useMemo(() => auditWorkbook(workbook), [workbook]);

  // Keep activeSheetName synced when workbook changes
  useEffect(() => {
    if (!workbook.sheets.some((s) => s.name === activeSheetName)) {
      setActiveSheetName(workbook.sheets[0]?.name ?? "");
    }
  }, [workbook, activeSheetName]);

  const activeSheet: SheetModel | undefined = useMemo(
    () => workbook.sheets.find((s) => s.name === activeSheetName) ?? workbook.sheets[0],
    [workbook.sheets, activeSheetName]
  );

  // Map sheet -> address -> findings[]
  const findingsByCell = useMemo(() => {
    const map = new Map<string, SanityFinding[]>();
    for (const f of report.findings) {
      const addresses = expandCellAddresses(f.cell);
      for (const addr of addresses) {
        const key = `${f.sheet}!${addr}`;
        const existing = map.get(key);
        if (existing) {
          existing.push(f);
        } else {
          map.set(key, [f]);
        }
      }
    }
    return map;
  }, [report.findings]);

  // Per-sheet severity counts for sheet tab badges
  const sheetFindingCounts = useMemo(() => {
    const counts: Record<string, { wrong: number; fragile: number }> = {};
    for (const s of workbook.sheets) {
      counts[s.name] = { wrong: 0, fragile: 0 };
    }
    for (const f of report.findings) {
      if (!counts[f.sheet]) {
        counts[f.sheet] = { wrong: 0, fragile: 0 };
      }
      if (f.severity === "wrong_now") counts[f.sheet].wrong += 1;
      else counts[f.sheet].fragile += 1;
    }
    return counts;
  }, [workbook.sheets, report.findings]);

  const filteredFindings = useMemo(() => {
    return report.findings.filter((f) => {
      if (severityFilter !== "all" && f.severity !== severityFilter) return false;
      if (categoryFilter !== "all" && f.category !== categoryFilter) return false;
      return true;
    });
  }, [report.findings, severityFilter, categoryFilter]);

  const selectPreset = useCallback((presetId: string) => {
    const preset = SANITY_FIXTURE_PRESETS.find((p) => p.id === presetId);
    if (!preset) return;
    const evaluated = evaluateWorkbook(preset.build());
    setActivePresetId(preset.id);
    setWorkbook(evaluated);
    setActiveSheetName(evaluated.sheets[0]?.name ?? "");
    setSelectedCell(null);
    setActiveFindingId(null);
    setUploadError(null);
  }, []);

  const handleFileObject = useCallback(async (file: File) => {
    setUploadError(null);
    try {
      const lower = file.name.toLowerCase();
      let parsed: WorkbookModel;
      if (lower.endsWith(".csv")) {
        const text = await file.text();
        parsed = parseCsvText(text, file.name);
      } else if (lower.endsWith(".xlsx") || lower.endsWith(".xlsm")) {
        const buffer = await file.arrayBuffer();
        parsed = parseWorkbookBuffer(buffer, file.name);
      } else {
        throw new Error("Unsupported file format. Please upload .xlsx, .xlsm, or .csv.");
      }
      const evaluated = evaluateWorkbook(parsed);
      setActivePresetId("uploaded");
      setWorkbook(evaluated);
      setActiveSheetName(evaluated.sheets[0]?.name ?? "");
      setSelectedCell(null);
      setActiveFindingId(null);
    } catch (err) {
      const message = err instanceof Error ? err.message : "Failed to parse uploaded workbook.";
      setUploadError(message);
    }
  }, []);

  const handleFileInput = (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      void handleFileObject(file);
    }
    e.target.value = "";
  };

  const handleDrop = (e: DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) {
      void handleFileObject(file);
    }
  };

  const handleDownloadXlsx = () => {
    try {
      const bytes = serializeWorkbookToXlsx(workbook);
      const copy = new Uint8Array(bytes.byteLength);
      copy.set(bytes);
      const blob = new Blob([copy], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      });
      const url = URL.createObjectURL(blob);
      const base = workbook.fileName.replace(/\.(xlsx|xlsm|csv)$/i, "");
      const link = document.createElement("a");
      link.href = url;
      link.download = `${base}.xlsx`;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      URL.revokeObjectURL(url);
    } catch (err) {
      setUploadError(err instanceof Error ? err.message : "Failed to export .xlsx workbook.");
    }
  };

  const handleCopyMarkdown = async () => {
    const ok = await copyTextToClipboard(report.markdown);
    if (ok) {
      setCopiedMarkdown(true);
      window.setTimeout(() => setCopiedMarkdown(false), 2000);
    }
  };

  const jumpToFinding = useCallback(
    (finding: SanityFinding) => {
      setActiveFindingId(finding.id);
      const addresses = expandCellAddresses(finding.cell);
      const targetAddress = addresses[0] ?? "A1";
      const targetSheetObj = workbook.sheets.find((s) => s.name === finding.sheet);
      if (targetSheetObj) {
        const parsed = parseSingleAddress(targetAddress);
        if (parsed && targetSheetObj.hiddenRows.includes(parsed.row)) {
          setShowHiddenRows(true);
        }
        setActiveSheetName(finding.sheet);
      }
      setSelectedCell({ sheet: finding.sheet, address: targetAddress });
      const key = `${finding.sheet}!${targetAddress}`;
      setFlashCellKey(key);
      window.setTimeout(() => {
        const el = cellRefs.current[key];
        if (el) {
          el.scrollIntoView({ behavior: "smooth", block: "center", inline: "center" });
        }
      }, 45);
      window.setTimeout(() => {
        setFlashCellKey((prev) => (prev === key ? null : prev));
      }, 1900);
    },
    [workbook.sheets]
  );

  // Selected cell detail
  const inspectedCell: CellRecord | undefined = useMemo(() => {
    if (!selectedCell) return undefined;
    const sheet = workbook.sheets.find((s) => s.name === selectedCell.sheet);
    return sheet?.cells[selectedCell.address];
  }, [selectedCell, workbook.sheets]);

  const inspectedFindings: SanityFinding[] = useMemo(() => {
    if (!selectedCell) return [];
    return findingsByCell.get(`${selectedCell.sheet}!${selectedCell.address}`) ?? [];
  }, [selectedCell, findingsByCell]);

  const activePresetMeta = SANITY_FIXTURE_PRESETS.find((p) => p.id === activePresetId);

  const hiddenRowSet = useMemo(
    () => new Set(activeSheet?.hiddenRows ?? []),
    [activeSheet]
  );

  const maxRow = activeSheet ? Math.max(activeSheet.maxRow, 1) : 1;
  const maxCol = activeSheet ? Math.max(activeSheet.maxCol, 1) : 1;

  const visibleRows = useMemo(() => {
    const rows: number[] = [];
    for (let r = 1; r <= maxRow; r += 1) {
      if (!showHiddenRows && hiddenRowSet.has(r)) continue;
      rows.push(r);
    }
    return rows;
  }, [maxRow, showHiddenRows, hiddenRowSet]);

  const cols = useMemo(() => {
    const list: number[] = [];
    for (let c = 1; c <= maxCol; c += 1) {
      list.push(c);
    }
    return list;
  }, [maxCol]);

  const totalCacheIssues = report.stats.staleCacheCells + report.stats.missingCacheCells;

  return (
    <div
      style={{ display: "flex", flexDirection: "column", gap: "16px" }}
      onDragOver={(e) => {
        e.preventDefault();
        setIsDragging(true);
      }}
      onDragLeave={() => setIsDragging(false)}
      onDrop={handleDrop}
    >
      {/* Preset & Actions Toolbar */}
      <div
        className="workbench-toolbar"
        style={
          isDragging
            ? { borderColor: "var(--accent-brand)", background: "var(--prov-input-bg)" }
            : undefined
        }
      >
        <div className="preset-group">
          <span className="preset-label">Workbooks</span>
          {SANITY_FIXTURE_PRESETS.map((preset) => (
            <button
              key={preset.id}
              type="button"
              className={`preset-pill ${activePresetId === preset.id ? "active" : ""}`}
              onClick={() => selectPreset(preset.id)}
              title={getPresetHint(preset)}
            >
              {getPresetLabel(preset)}
            </button>
          ))}
          {activePresetId === "uploaded" && (
            <span className="badge badge-info mono">Uploaded: {workbook.fileName}</span>
          )}
        </div>

        <div className="toolbar-actions">
          <label className="file-upload-label" title="Upload or drag-and-drop .xlsx, .xlsm, or .csv">
            <Upload size={14} />
            Upload .xlsx / .csv
            <input
              type="file"
              accept=".xlsx,.xlsm,.csv"
              onChange={handleFileInput}
            />
          </label>

          <button
            type="button"
            className="btn"
            onClick={handleDownloadXlsx}
            title="Download current workbook as an Excel .xlsx file"
          >
            <Download size={14} />
            Download .xlsx
          </button>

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
          <OctagonAlert size={18} style={{ flexShrink: 0, marginTop: "1px" }} />
          <div>
            <div className="alert-title">Workbook Parse Error</div>
            <div>{uploadError}</div>
          </div>
        </div>
      )}

      {/* Top KPI Strip */}
      <div className="kpi-grid">
        <div className={`kpi-card kpi-verdict-${report.verdict}`}>
          <div className="kpi-label">
            <span>Audit Verdict</span>
            <span className="mono">{report.sourceKind.toUpperCase()}</span>
          </div>
          <div className="kpi-value kpi-value-sm" style={{ fontFamily: "var(--font-sans)" }}>
            {report.verdictLabel}
          </div>
          <div className="kpi-meta">{report.verdictRationale}</div>
        </div>

        <div className="kpi-card">
          <div className="kpi-label">
            <span>Wrong now (&times;)</span>
            <XCircle size={14} color={report.stats.wrongNow > 0 ? "var(--sev-wrong)" : "var(--status-clean)"} />
          </div>
          <div className={`kpi-value ${report.stats.wrongNow > 0 ? "text-wrong" : "text-clean"}`}>
            {report.stats.wrongNow}
          </div>
          <div className="kpi-meta">
            {report.stats.wrongNow > 0
              ? "Active errors or broken ties blocking sign-off"
              : "Zero active errors or broken ties"}
          </div>
        </div>

        <div className="kpi-card">
          <div className="kpi-label">
            <span>Fragile (&#9888;)</span>
            <AlertTriangle size={14} color={report.stats.fragile > 0 ? "var(--sev-fragile)" : "var(--status-clean)"} />
          </div>
          <div className={`kpi-value ${report.stats.fragile > 0 ? "text-fragile" : "text-clean"}`}>
            {report.stats.fragile}
          </div>
          <div className="kpi-meta">
            {report.stats.fragile > 0
              ? "Structural risks that will break on next refresh"
              : "No fragile overrides or hidden risks"}
          </div>
        </div>

        <div className="kpi-card">
          <div className="kpi-label">
            <span>Stale / Missing Cache</span>
            <Info size={14} color="var(--ink-faint)" />
          </div>
          <div className={`kpi-value ${totalCacheIssues > 0 ? "text-wrong" : "text-clean"}`}>
            {report.stats.staleCacheCells}{" "}
            <span style={{ fontSize: "13px", fontWeight: 500, color: "var(--ink-muted)" }}>
              / {report.stats.missingCacheCells} missing
            </span>
          </div>
          <div className="kpi-meta">
            <span className="mono">{report.stats.formulaCells}</span> formula cells across{" "}
            <span className="mono">{report.tabs.length}</span> tab{report.tabs.length === 1 ? "" : "s"}
          </div>
        </div>

        <div className="kpi-card">
          <div className="kpi-label">
            <span>Pass Coverage</span>
            <ShieldCheck size={14} color="var(--status-clean)" />
          </div>
          <div style={{ display: "flex", alignItems: "center", gap: "6px", flexWrap: "wrap", marginTop: "3px" }}>
            <span className="badge badge-clean mono">
              {report.reviewedClean.length} clean
            </span>
            <span className="badge badge-limited mono">
              {report.whatPassCantSee.length} scope note{report.whatPassCantSee.length === 1 ? "" : "s"}
            </span>
          </div>
          <div className="kpi-meta" style={{ marginTop: "3px" }}>
            {report.reviewedClean.length} of 5 checklist categories clean ·{" "}
            <span className="mono">{report.stats.totalCells}</span> cells audited
          </div>
        </div>
      </div>

      {/* Main Split Workbench */}
      <div className="sanity-split">
        {/* Left/Main Panel: Interactive Spreadsheet Grid */}
        <div className="card" style={{ overflow: "hidden" }}>
          <div className="card-header">
            <div className="card-title-block">
              <h3 className="card-title">
                <FileSpreadsheet size={16} />
                {report.modelName}
                <span className="badge badge-neutral mono" style={{ fontWeight: 500 }}>
                  {report.periodCovered}
                </span>
              </h3>
              <p className="card-subtitle">
                Click any cell to inspect formula AST, cached vs live recomputed value, and linked findings
              </p>
            </div>

            <div className="segmented-control" role="tablist" aria-label="Grid view mode">
              <button
                type="button"
                className={`segmented-btn ${viewMode === "computed" ? "active" : ""}`}
                onClick={() => setViewMode("computed")}
              >
                Recomputed Live
              </button>
              <button
                type="button"
                className={`segmented-btn ${viewMode === "cached" ? "active" : ""}`}
                onClick={() => setViewMode("cached")}
              >
                Cached data_only=True
              </button>
              <button
                type="button"
                className={`segmented-btn ${viewMode === "formula" ? "active" : ""}`}
                onClick={() => setViewMode("formula")}
              >
                Formula View data_only=False
              </button>
            </div>
          </div>

          {/* Sheet Tabs & Hidden Rows Toggle */}
          <div className="sheet-controls-bar">
            <div className="sheet-tabs" role="tablist" aria-label="Workbook sheets">
              {workbook.sheets.map((sheet) => {
                const counts = sheetFindingCounts[sheet.name] ?? { wrong: 0, fragile: 0 };
                const active = sheet.name === activeSheet?.name;
                return (
                  <button
                    key={sheet.name}
                    type="button"
                    role="tab"
                    aria-selected={active}
                    className={`sheet-tab-btn ${active ? "active" : ""}`}
                    onClick={() => setActiveSheetName(sheet.name)}
                  >
                    <span>{sheet.name}</span>
                    {counts.wrong > 0 && (
                      <span className="tab-count-dot wrong" title={`${counts.wrong} wrong now`}>
                        &times;{counts.wrong}
                      </span>
                    )}
                    {counts.fragile > 0 && (
                      <span className="tab-count-dot fragile" title={`${counts.fragile} fragile`}>
                        &#9888;{counts.fragile}
                      </span>
                    )}
                  </button>
                );
              })}
            </div>

            {activeSheet && activeSheet.hiddenRows.length > 0 && (
              <label className="toggle-checkbox">
                <input
                  type="checkbox"
                  checked={showHiddenRows}
                  onChange={(e) => setShowHiddenRows(e.target.checked)}
                />
                {showHiddenRows ? <Eye size={13} /> : <EyeOff size={13} />}
                <span>
                  Show Hidden Rows ({activeSheet.hiddenRows.length})
                </span>
              </label>
            )}
          </div>

          {/* Aleph Provenance Color Legend */}
          <div className="provenance-legend">
            <div className="legend-items">
              <span className="legend-item">
                <span className="legend-swatch" style={{ background: "var(--prov-input)" }} />
                <span style={{ color: "var(--prov-input)", fontWeight: 600 }}>Blue</span> = Input
              </span>
              <span className="legend-item">
                <span className="legend-swatch" style={{ background: "var(--prov-same-tab)" }} />
                <span style={{ color: "var(--prov-same-tab)", fontWeight: 600 }}>Black</span> = Same-tab formula
              </span>
              <span className="legend-item">
                <span className="legend-swatch" style={{ background: "var(--prov-cross-tab)" }} />
                <span style={{ color: "var(--prov-cross-tab)", fontWeight: 600 }}>Green</span> = Cross-tab formula
              </span>
              <span className="legend-item">
                <span
                  className="legend-swatch"
                  style={{ background: "var(--sev-wrong-bg)", border: "1px solid var(--sev-wrong)" }}
                />
                <span>&times; Wrong now</span>
              </span>
              <span className="legend-item">
                <span
                  className="legend-swatch"
                  style={{ background: "var(--sev-fragile-bg)", border: "1px solid var(--sev-fragile)" }}
                />
                <span>&#9888; Fragile</span>
              </span>
            </div>
            <span className="mono" style={{ fontSize: "11px", color: "var(--ink-faint)" }}>
              Aleph Excel Color Standard
            </span>
          </div>

          {/* Interactive Grid */}
          {activeSheet && (
            <div className="grid-scroll-wrap">
              <table className="spreadsheet-table">
                <thead>
                  <tr>
                    <th className="corner-cell">#</th>
                    {cols.map((c) => (
                      <th key={c}>{indexToCol(c)}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {visibleRows.map((r) => {
                    const isHidden = hiddenRowSet.has(r);
                    const firstCell = activeSheet.cells[`A${r}`];
                    const firstLabel =
                      typeof firstCell?.cachedValue === "string"
                        ? firstCell.cachedValue.toLowerCase()
                        : "";
                    const isTotalRow =
                      firstLabel.includes("total") ||
                      firstLabel.includes("gross profit") ||
                      firstLabel.includes("ebitda") ||
                      firstLabel.includes("net income") ||
                      firstLabel.includes("margin");
                    const isSectionHeader =
                      r === 1 ||
                      (firstCell &&
                        typeof firstCell.cachedValue === "string" &&
                        !activeSheet.cells[`B${r}`]?.formula &&
                        typeof activeSheet.cells[`B${r}`]?.cachedValue === "string");

                    return (
                      <tr
                        key={r}
                        className={[
                          isHidden ? "row-hidden" : "",
                          isTotalRow ? "row-total" : "",
                          !isTotalRow && isSectionHeader ? "row-section-header" : "",
                        ]
                          .filter(Boolean)
                          .join(" ")}
                      >
                        <th className="row-header">
                          <span>{r}</span>
                          {isHidden && <span className="row-hidden-pill">HIDDEN</span>}
                        </th>

                        {cols.map((c) => {
                          const addr = `${indexToCol(c)}${r}`;
                          const cell = activeSheet.cells[addr];
                          const key = `${activeSheet.name}!${addr}`;
                          const cellFindings = findingsByCell.get(key) ?? [];
                          const hasWrong = cellFindings.some((f) => f.severity === "wrong_now");
                          const hasFragile = !hasWrong && cellFindings.length > 0;
                          const prov = resolveProvenance(cell);
                          const isSelected =
                            selectedCell?.sheet === activeSheet.name &&
                            selectedCell?.address === addr;
                          const isFlashing = flashCellKey === key;

                          const isStale =
                            Boolean(cell?.formula) &&
                            cell?.computedValue !== undefined &&
                            valuesDiffer(cell.cachedValue, cell.computedValue);

                          let displayText = "";
                          let alignRight = false;

                          if (cell) {
                            if (viewMode === "formula") {
                              if (cell.formula) {
                                displayText = `=${cell.formula}`;
                              } else {
                                displayText = formatCellValue(cell.cachedValue, cell.numberFormat);
                              }
                            } else if (viewMode === "cached") {
                              if (cell.cachedValue === null && cell.formula) {
                                displayText = "(missing cache)";
                              } else {
                                displayText = formatCellValue(cell.cachedValue, cell.numberFormat);
                                alignRight = typeof cell.cachedValue === "number";
                              }
                            } else {
                              if (cell.error) {
                                displayText = cell.error;
                              } else {
                                const liveVal =
                                  cell.computedValue !== undefined
                                    ? cell.computedValue
                                    : cell.cachedValue;
                                displayText = formatCellValue(liveVal, cell.numberFormat);
                                alignRight = typeof liveVal === "number";
                              }
                            }
                          }

                          const classNames = [
                            "sheet-cell",
                            `prov-${prov}`,
                            viewMode === "formula"
                              ? "formula-mode"
                              : alignRight
                                ? "align-right"
                                : "align-left",
                            hasWrong ? "cell-has-wrong" : "",
                            hasFragile ? "cell-has-fragile" : "",
                            isSelected ? "cell-selected" : "",
                            isFlashing ? "cell-flash" : "",
                          ]
                            .filter(Boolean)
                            .join(" ");

                          return (
                            <td
                              key={addr}
                              ref={(el) => {
                                cellRefs.current[key] = el;
                              }}
                              className={classNames}
                              title={
                                cell?.formula
                                  ? `${key}: =${cell.formula}`
                                  : `${key}: ${displayText || "(empty)"}`
                              }
                              onClick={() =>
                                setSelectedCell({ sheet: activeSheet.name, address: addr })
                              }
                            >
                              <span
                                style={
                                  viewMode === "cached" && cell?.cachedValue === null && cell?.formula
                                    ? { fontStyle: "italic", color: "var(--sev-wrong)", fontSize: "11px" }
                                    : undefined
                                }
                              >
                                {displayText}
                              </span>

                              {cellFindings.length > 0 ? (
                                <span
                                  className={`cell-finding-marker ${hasWrong ? "wrong" : "fragile"}`}
                                  aria-hidden="true"
                                >
                                  {hasWrong ? "×" : "⚠"}
                                </span>
                              ) : isStale ? (
                                <span
                                  className="cell-stale-dot"
                                  title="Stale cached value differs from recomputed value"
                                />
                              ) : null}
                            </td>
                          );
                        })}
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          )}

          {/* Click-to-Inspect Cell Drawer */}
          <div className="cell-inspector">
            {selectedCell ? (
              <>
                <div className="cell-inspector-head">
                  <div style={{ display: "flex", alignItems: "center", gap: "8px", flexWrap: "wrap" }}>
                    <span className="cell-address-chip">
                      {selectedCell.sheet}!{selectedCell.address}
                    </span>
                    <span
                      className={`badge ${
                        resolveProvenance(inspectedCell) === "error"
                          ? "badge-wrong"
                          : resolveProvenance(inspectedCell) === "input"
                            ? "badge-info"
                            : resolveProvenance(inspectedCell) === "formula_cross_tab"
                              ? "badge-clean"
                              : "badge-neutral"
                      }`}
                    >
                      {provenanceLabel(resolveProvenance(inspectedCell))}
                    </span>
                    {inspectedCell?.numberFormat && (
                      <span className="mono" style={{ fontSize: "11px", color: "var(--ink-faint)" }}>
                        Format: {inspectedCell.numberFormat}
                      </span>
                    )}
                  </div>
                  <button
                    type="button"
                    className="btn btn-ghost btn-sm"
                    onClick={() => setSelectedCell(null)}
                  >
                    Clear selection
                  </button>
                </div>

                <div className="cell-inspector-grid">
                  <div className="inspector-field">
                    <div className="inspector-field-label">Raw Formula (data_only=False)</div>
                    <div className="inspector-field-val">
                      {inspectedCell?.formula ? `=${inspectedCell.formula}` : "— (hardcoded / literal)"}
                    </div>
                  </div>
                  <div className="inspector-field">
                    <div className="inspector-field-label">Cached Value (data_only=True)</div>
                    <div className="inspector-field-val">
                      {inspectedCell?.cachedValue === null || inspectedCell?.cachedValue === undefined
                        ? "(null / missing)"
                        : formatCellValue(inspectedCell.cachedValue, inspectedCell.numberFormat)}
                    </div>
                  </div>
                  <div className="inspector-field">
                    <div className="inspector-field-label">Recomputed Live Value</div>
                    <div className="inspector-field-val">
                      {inspectedCell?.error
                        ? inspectedCell.error
                        : inspectedCell?.computedValue !== undefined
                          ? formatCellValue(inspectedCell.computedValue, inspectedCell.numberFormat)
                          : formatCellValue(inspectedCell?.cachedValue, inspectedCell?.numberFormat) || "—"}
                    </div>
                  </div>
                </div>

                {inspectedCell?.formula &&
                  inspectedCell.computedValue !== undefined &&
                  valuesDiffer(inspectedCell.cachedValue, inspectedCell.computedValue) && (
                    <div className="inspector-drift-box">
                      <ShieldAlert size={15} style={{ flexShrink: 0 }} />
                      <span>
                        <strong>Stale / Missing Cache Drift:</strong> Cached{" "}
                        <span className="mono">
                          {inspectedCell.cachedValue === null
                            ? "null"
                            : formatCellValue(inspectedCell.cachedValue, inspectedCell.numberFormat)}
                        </span>{" "}
                        &ne; Recomputed{" "}
                        <span className="mono">
                          {formatCellValue(inspectedCell.computedValue, inspectedCell.numberFormat)}
                        </span>
                        {typeof inspectedCell.cachedValue === "number" &&
                          typeof inspectedCell.computedValue === "number" && (
                            <>
                              {" "}
                              (drift{" "}
                              <span className="mono">
                                {formatNumberByFormat(
                                  inspectedCell.computedValue - inspectedCell.cachedValue,
                                  inspectedCell.numberFormat
                                )}
                              </span>
                              )
                            </>
                          )}
                      </span>
                    </div>
                  )}

                {inspectedCell?.comment && (
                  <div style={{ fontSize: "12px", color: "var(--ink-secondary)" }}>
                    <strong>Cell Comment:</strong> {inspectedCell.comment}
                  </div>
                )}

                {inspectedFindings.length > 0 && (
                  <div style={{ display: "flex", flexDirection: "column", gap: "6px" }}>
                    <div className="inspector-field-label">
                      Linked Audit Findings ({inspectedFindings.length})
                    </div>
                    {inspectedFindings.map((f) => (
                      <div
                        key={f.id}
                        style={{
                          background: "#ffffff",
                          border: `1px solid ${f.severity === "wrong_now" ? "var(--sev-wrong-border)" : "var(--sev-fragile-border)"}`,
                          borderRadius: "7px",
                          padding: "8px 10px",
                          fontSize: "12px",
                        }}
                      >
                        <div style={{ display: "flex", alignItems: "center", gap: "6px", marginBottom: "3px" }}>
                          <span
                            className={`badge ${f.severity === "wrong_now" ? "badge-wrong" : "badge-fragile"}`}
                          >
                            {f.severity === "wrong_now" ? "× Wrong now" : "⚠ Fragile"}
                          </span>
                          <span className="badge badge-neutral">{f.category}</span>
                        </div>
                        <div style={{ fontWeight: 600, color: "var(--ink-primary)" }}>{f.issue}</div>
                        <div style={{ color: "var(--ink-muted)", marginTop: "2px" }}>
                          <strong>Fix:</strong> {f.fix}
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </>
            ) : (
              <div style={{ fontSize: "12.5px", color: "var(--ink-muted)", display: "flex", alignItems: "center", gap: "8px" }}>
                <Info size={14} />
                <span>
                  Click any cell in the spreadsheet grid (or any finding on the right) to inspect its formula, cached vs recomputed value, and linked audit checks.
                </span>
              </div>
            )}
          </div>
        </div>

        {/* Right Panel: Aleph Model Sanity Report */}
        <div className="report-stack">
          {/* Fix These First Top-3 Card */}
          <div className="card">
            <div className="card-header">
              <div className="card-title-block">
                <h3 className="card-title">
                  {report.fixFirst.length > 0 ? (
                    <OctagonAlert size={16} color="var(--sev-wrong)" />
                  ) : (
                    <CheckCircle2 size={16} color="var(--status-clean)" />
                  )}
                  Fix These First
                </h3>
                <p className="card-subtitle">
                  {report.fixFirst.length > 0
                    ? "Top priority issues ranked by decision impact — click to jump to cell"
                    : "Highest-priority remediation queue is clear"}
                </p>
              </div>
              <span
                className={`badge ${
                  report.verdict === "clean"
                    ? "badge-clean"
                    : report.verdict === "dont_send"
                      ? "badge-wrong"
                      : report.verdict === "sendable_after_fixes"
                        ? "badge-fragile"
                        : "badge-limited"
                }`}
              >
                {report.verdictLabel}
              </span>
            </div>

            <div className="card-body">
              {report.fixFirst.length === 0 ? (
                <div className="clean-empty-state" style={{ padding: "14px 8px" }}>
                  <CheckCircle2 size={24} color="var(--status-clean)" />
                  <div style={{ fontWeight: 600, color: "var(--ink-primary)" }}>
                    {report.verdict === "clean"
                      ? "Zero findings — workbook ties cleanly across all tabs."
                      : "No blocking formula errors detected in this limited pass."}
                  </div>
                </div>
              ) : (
                <div className="fix-first-list">
                  {report.fixFirst.slice(0, 3).map((finding, idx) => (
                    <button
                      key={finding.id}
                      type="button"
                      className={`fix-first-item ${finding.severity === "fragile" ? "sev-fragile" : ""}`}
                      onClick={() => jumpToFinding(finding)}
                    >
                      <div className="fix-first-top">
                        <span className="finding-loc">
                          #{idx + 1} &middot; {finding.location}
                        </span>
                        <span
                          className={`badge ${
                            finding.severity === "wrong_now" ? "badge-wrong" : "badge-fragile"
                          }`}
                        >
                          {finding.severity === "wrong_now" ? "× Wrong now" : "⚠ Fragile"}
                        </span>
                      </div>
                      <div className="finding-issue">{finding.issue}</div>
                      <div className="finding-fix">
                        <strong>Fix:</strong> {finding.fix}
                      </div>
                    </button>
                  ))}
                </div>
              )}
            </div>
          </div>

          {/* Filterable Findings List */}
          <div className="card" style={{ overflow: "hidden" }}>
            <div className="card-header">
              <div className="card-title-block">
                <h3 className="card-title">
                  All Findings ({filteredFindings.length}
                  {filteredFindings.length !== report.findings.length
                    ? ` of ${report.findings.length}`
                    : ""}
                  )
                </h3>
                <p className="card-subtitle">Click any finding to highlight and scroll to its cell</p>
              </div>
            </div>

            <div className="findings-filter-row">
              <div className="segmented-control">
                <button
                  type="button"
                  className={`segmented-btn ${severityFilter === "all" ? "active" : ""}`}
                  onClick={() => setSeverityFilter("all")}
                >
                  All ({report.findings.length})
                </button>
                <button
                  type="button"
                  className={`segmented-btn ${severityFilter === "wrong_now" ? "active" : ""}`}
                  onClick={() => setSeverityFilter("wrong_now")}
                >
                  &times; Wrong now ({report.stats.wrongNow})
                </button>
                <button
                  type="button"
                  className={`segmented-btn ${severityFilter === "fragile" ? "active" : ""}`}
                  onClick={() => setSeverityFilter("fragile")}
                >
                  &#9888; Fragile ({report.stats.fragile})
                </button>
              </div>

              <select
                className="filter-select"
                aria-label="Filter findings by category"
                value={categoryFilter}
                onChange={(e) => setCategoryFilter(e.target.value as "all" | SanityCategory)}
              >
                <option value="all">All Categories</option>
                {SANITY_CATEGORIES.map((cat) => (
                  <option key={cat} value={cat}>
                    {cat}
                  </option>
                ))}
              </select>
            </div>

            <div className="findings-list">
              {filteredFindings.length === 0 ? (
                <div className="clean-empty-state">
                  <ShieldCheck size={22} color="var(--status-clean)" />
                  <div style={{ fontWeight: 600, color: "var(--ink-primary)" }}>
                    {report.findings.length === 0
                      ? "All checked categories passed with 0 findings"
                      : "No findings match the current filter"}
                  </div>
                </div>
              ) : (
                filteredFindings.map((finding) => (
                  <button
                    key={finding.id}
                    type="button"
                    className={`finding-row ${activeFindingId === finding.id ? "active" : ""}`}
                    onClick={() => jumpToFinding(finding)}
                  >
                    <div className="fix-first-top">
                      <span className="finding-loc">{finding.location}</span>
                      <div style={{ display: "flex", alignItems: "center", gap: "5px", flexWrap: "wrap" }}>
                        <span className="badge badge-neutral" style={{ fontSize: "10.5px" }}>
                          {finding.category}
                        </span>
                        <span
                          className={`badge ${
                            finding.severity === "wrong_now" ? "badge-wrong" : "badge-fragile"
                          }`}
                        >
                          {finding.severity === "wrong_now" ? "× Wrong now" : "⚠ Fragile"}
                        </span>
                      </div>
                    </div>

                    <div className="finding-issue">{finding.issue}</div>
                    <div className="finding-fix">
                      <strong>Fix:</strong> {finding.fix}
                    </div>

                    {finding.evidence?.formula && (
                      <div
                        className="mono"
                        style={{
                          fontSize: "11px",
                          color: "var(--ink-muted)",
                          background: "var(--bg-subtle)",
                          padding: "3px 7px",
                          borderRadius: "4px",
                          marginTop: "2px",
                        }}
                      >
                        Formula:{" "}
                        {finding.evidence.formula.startsWith("=")
                          ? finding.evidence.formula
                          : `=${finding.evidence.formula}`}
                        {finding.evidence.expectedPattern
                          ? ` · Expected: ${finding.evidence.expectedPattern}`
                          : ""}
                      </div>
                    )}
                  </button>
                ))
              )}
            </div>
          </div>

          {/* Reviewed Clean & What This Pass Can't See */}
          <div className="card">
            <div className="card-header">
              <div className="card-title-block">
                <h3 className="card-title">Reviewed Clean &amp; Category Status</h3>
              </div>
            </div>
            <div className="card-body" style={{ display: "flex", flexDirection: "column", gap: "12px" }}>
              <div className="category-pill-row">
                {report.categoryStatuses.map((cs) => (
                  <span
                    key={cs.category}
                    className={`badge ${
                      cs.state === "clean"
                        ? "badge-clean"
                        : cs.state === "findings"
                          ? "badge-wrong"
                          : "badge-limited"
                    }`}
                    title={cs.reason}
                  >
                    {cs.state === "clean" ? "✓" : cs.state === "findings" ? `• ${cs.findingCount}` : "○"}{" "}
                    {cs.category}
                    {cs.state === "not_assessable" ? " (N/A)" : ""}
                  </span>
                ))}
              </div>

              {report.categoryStatuses.some((cs) => cs.state === "not_assessable" && cs.reason) && (
                <div style={{ fontSize: "12px", color: "var(--ink-muted)" }}>
                  {report.categoryStatuses
                    .filter((cs) => cs.state === "not_assessable" && cs.reason)
                    .map((cs) => (
                      <div key={cs.category}>
                        <strong>{cs.category}:</strong> {cs.reason}
                      </div>
                    ))}
                </div>
              )}

              <div style={{ borderTop: "1px solid var(--border-hairline)", paddingTop: "10px" }}>
                <div
                  style={{
                    fontSize: "11.5px",
                    fontWeight: 700,
                    textTransform: "uppercase",
                    letterSpacing: "0.05em",
                    color: "var(--ink-faint)",
                    marginBottom: "6px",
                  }}
                >
                  What This Pass Can&rsquo;t See
                </div>
                <ul className="bullet-list">
                  {report.whatPassCantSee.map((item, idx) => (
                    <li key={idx}>{item}</li>
                  ))}
                </ul>
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}
