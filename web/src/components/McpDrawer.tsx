import { useEffect, useMemo, useState } from "react";
import {
  ArrowLeftRight,
  Check,
  Copy,
  Play,
  PlugZap,
  Terminal,
  X,
} from "lucide-react";
import type { BudgetDigestInput, EvalTrack } from "@core/types";
import { evaluateWorkbook } from "@core/workbook/evaluator";
import { SANITY_FIXTURE_PRESETS } from "@core/workbook/fixtures";
import { auditWorkbook } from "@core/sanity/auditor";
import { buildBudgetChangeDigest } from "@core/digest/digest";
import { DIGEST_FIXTURE_PRESETS } from "@core/digest/fixtures";
import { runAllEvals } from "@core/evals/runner";
import {
  TIECHECK_MCP_TOOLS,
  createMcpHandler,
  type JsonRpcRequest,
} from "@core/mcp/contract";

interface McpDrawerProps {
  open: boolean;
  onClose: () => void;
}

interface PresetRpcTemplate {
  id: string;
  label: string;
  request: JsonRpcRequest;
}

const RPC_TEMPLATES: PresetRpcTemplate[] = [
  {
    id: "tools-list",
    label: "tools/list",
    request: {
      jsonrpc: "2.0",
      id: 1,
      method: "tools/list",
    },
  },
  {
    id: "call-audit",
    label: "call: audit_workbook",
    request: {
      jsonrpc: "2.0",
      id: 2,
      method: "tools/call",
      params: {
        name: "tiecheck_audit_workbook",
        arguments: {
          presetId: "broken-fy27",
          includeMarkdown: false,
        },
      },
    },
  },
  {
    id: "call-diff",
    label: "call: diff_budgets",
    request: {
      jsonrpc: "2.0",
      id: 3,
      method: "tools/call",
      params: {
        name: "tiecheck_diff_budgets",
        arguments: {
          presetId: "fy27-v3-v4",
          keyMetric: "EBITDA",
        },
      },
    },
  },
  {
    id: "call-evals",
    label: "call: run_evals",
    request: {
      jsonrpc: "2.0",
      id: 4,
      method: "tools/call",
      params: {
        name: "tiecheck_run_evals",
        arguments: {
          track: "all",
        },
      },
    },
  },
  {
    id: "initialize",
    label: "initialize",
    request: {
      jsonrpc: "2.0",
      id: 0,
      method: "initialize",
    },
  },
];

const ALEPH_PAIRING_NOTES: Record<string, string> = {
  tiecheck_audit_workbook:
    "Verifies spreadsheet formulas & cached values locally before Aleph's hosted evaluate_aleph_function writes back to ERP/FP&A models.",
  tiecheck_diff_budgets:
    "Supplies deterministic 4-tier alignment, exact tie proof, and strict non-hallucination attribution alongside Aleph's compare_spreadsheet_versions.",
  tiecheck_run_evals:
    "Continuously gates FP&A skill behavior across 48 spec cases and 10x shuffle invariance alongside Aleph's run_checks.",
};

export function McpDrawer({ open, onClose }: McpDrawerProps) {
  const [activeTemplateId, setActiveTemplateId] = useState<string>("tools-list");
  const [requestText, setRequestText] = useState<string>(() =>
    JSON.stringify(RPC_TEMPLATES[0].request, null, 2)
  );
  const [responseText, setResponseText] = useState<string>("");
  const [lastDurationMs, setLastDurationMs] = useState<number | null>(null);
  const [rpcError, setRpcError] = useState<string | null>(null);
  const [copiedResp, setCopiedResp] = useState<boolean>(false);

  const handler = useMemo(
    () =>
      createMcpHandler({
        audit: (args) => {
          const presetId = typeof args?.presetId === "string" ? args.presetId : undefined;
          const preset =
            (presetId ? SANITY_FIXTURE_PRESETS.find((p) => p.id === presetId) : undefined) ??
            SANITY_FIXTURE_PRESETS[0];
          const evaluated = evaluateWorkbook(preset.build());
          const report = auditWorkbook(evaluated);
          const includeMarkdown = args?.includeMarkdown !== false;
          if (!includeMarkdown) {
            const { markdown: _omit, ...rest } = report;
            void _omit;
            return rest;
          }
          return report;
        },
        diff: (args) => {
          const presetId = typeof args?.presetId === "string" ? args.presetId : "fy27-v3-v4";
          const preset =
            DIGEST_FIXTURE_PRESETS.find((p) => p.id === presetId) ?? DIGEST_FIXTURE_PRESETS[0];
          const input: BudgetDigestInput = preset.build();
          if (
            args?.keyMetric === "EBITDA" ||
            args?.keyMetric === "Operating Income" ||
            args?.keyMetric === "Total OpEx"
          ) {
            input.keyMetric = args.keyMetric;
          }
          if (args?.confirmedRenames && typeof args.confirmedRenames === "object") {
            const rawMap = args.confirmedRenames as Record<string, unknown>;
            const clean: Record<string, string> = {};
            for (const [k, v] of Object.entries(rawMap)) {
              if (typeof v === "string") clean[k] = v;
            }
            input.confirmedRenames = clean;
          }
          const report = buildBudgetChangeDigest(input);
          const { markdown: _omit, ...summary } = report;
          void _omit;
          return summary;
        },
        evals: (args) => {
          const suite = runAllEvals();
          const track = args?.track;
          if (track === "model-sanity-checker" || track === "budget-change-digest") {
            const filtered = suite.outcomes.filter((o) => o.track === (track as EvalTrack));
            return {
              track,
              totalCases: filtered.length,
              byMode: suite.byMode,
              invariance: suite.invariance,
              durationMs: suite.durationMs,
              sampleCaseIds: filtered.slice(0, 6).map((c) => c.id),
            };
          }
          return {
            totalCases: suite.totalCases,
            byMode: suite.byMode,
            invariance: suite.invariance,
            durationMs: suite.durationMs,
          };
        },
      }),
    []
  );

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === "Escape") onClose();
    };
    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, [open, onClose]);

  useEffect(() => {
    if (open && !responseText) {
      const t0 = performance.now();
      const res = handler(RPC_TEMPLATES[0].request);
      setLastDurationMs(performance.now() - t0);
      setResponseText(JSON.stringify(res, null, 2));
    }
  }, [open, responseText, handler]);

  if (!open) return null;

  const selectTemplate = (tpl: PresetRpcTemplate) => {
    setActiveTemplateId(tpl.id);
    setRequestText(JSON.stringify(tpl.request, null, 2));
    setRpcError(null);
  };

  const executeRequest = () => {
    setRpcError(null);
    try {
      const parsed = JSON.parse(requestText) as JsonRpcRequest;
      if (!parsed || typeof parsed !== "object" || typeof parsed.method !== "string") {
        throw new Error('Request must be a JSON-RPC 2.0 object containing a "method" string.');
      }
      const t0 = performance.now();
      const res = handler(parsed);
      const elapsed = performance.now() - t0;
      setLastDurationMs(elapsed);
      setResponseText(JSON.stringify(res, null, 2));
    } catch (err) {
      setRpcError(err instanceof Error ? err.message : "Invalid JSON-RPC request.");
    }
  };

  const copyResponse = async () => {
    if (!responseText) return;
    try {
      await navigator.clipboard.writeText(responseText);
      setCopiedResp(true);
      window.setTimeout(() => setCopiedResp(false), 1800);
    } catch {
      // ignore clipboard failures
    }
  };

  return (
    <div
      className="drawer-backdrop"
      role="dialog"
      aria-modal="true"
      aria-label="TieCheck MCP Contract Drawer"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div className="drawer-panel">
        <div className="drawer-header">
          <div>
            <div style={{ display: "flex", alignItems: "center", gap: "8px", flexWrap: "wrap" }}>
              <PlugZap size={17} color="var(--accent-brand)" />
              <h2 style={{ margin: 0, fontSize: "16px", fontWeight: 700, color: "var(--ink-primary)" }}>
                TieCheck MCP Tool Contract
              </h2>
              <span className="badge badge-info mono">JSON-RPC 2.0</span>
            </div>
            <p style={{ margin: "4px 0 0", fontSize: "12.5px", color: "var(--ink-muted)" }}>
              Deterministic local verification tools designed to pair cleanly with Aleph&rsquo;s hosted{" "}
              <span className="mono" style={{ color: "var(--ink-primary)" }}>
                https://mcp.getaleph.com/mcp
              </span>{" "}
              endpoint.
            </p>
          </div>
          <button
            type="button"
            className="btn btn-ghost btn-sm"
            aria-label="Close MCP Contract drawer"
            onClick={onClose}
          >
            <X size={16} />
          </button>
        </div>

        <div className="drawer-body">
          {/* Tool Cards */}
          <div style={{ display: "flex", flexDirection: "column", gap: "10px" }}>
            <div className="inspector-field-label">
              Exposed MCP Tools ({TIECHECK_MCP_TOOLS.length}) &amp; Aleph Endpoint Pairings
            </div>
            {TIECHECK_MCP_TOOLS.map((tool) => {
              const matchingTpl = RPC_TEMPLATES.find(
                (t) => t.request.params?.name === tool.name
              );
              return (
                <div key={tool.name} className="mcp-tool-card">
                  <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: "8px", flexWrap: "wrap" }}>
                    <span className="mono" style={{ fontWeight: 700, fontSize: "13px", color: "var(--ink-primary)" }}>
                      {tool.name}
                    </span>
                    {matchingTpl && (
                      <button
                        type="button"
                        className="btn btn-sm"
                        onClick={() => selectTemplate(matchingTpl)}
                      >
                        Load Call
                      </button>
                    )}
                  </div>

                  <div className="mcp-pairing-row">
                    <span className="badge badge-info mono">{tool.name}</span>
                    <ArrowLeftRight size={12} color="var(--ink-faint)" />
                    <span className="badge badge-clean mono">
                      Aleph MCP: {tool.alignsWithAlephTool}
                    </span>
                  </div>

                  <div style={{ fontSize: "12.5px", color: "var(--ink-secondary)" }}>
                    {tool.description}
                  </div>
                  <div style={{ fontSize: "11.5px", color: "var(--ink-muted)" }}>
                    <strong>Pairing role:</strong> {ALEPH_PAIRING_NOTES[tool.name]}
                  </div>
                </div>
              );
            })}
          </div>

          {/* Live JSON-RPC Simulator */}
          <div
            className="card"
            style={{ padding: "14px", display: "flex", flexDirection: "column", gap: "10px" }}
          >
            <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: "8px", flexWrap: "wrap" }}>
              <div style={{ display: "flex", alignItems: "center", gap: "6px", fontWeight: 700, fontSize: "13.5px" }}>
                <Terminal size={15} color="var(--accent-brand)" />
                Live JSON-RPC Request Simulator
              </div>
              <button
                type="button"
                className="btn btn-brand btn-sm"
                onClick={executeRequest}
              >
                <Play size={12} />
                Send JSON-RPC Request
              </button>
            </div>

            <div style={{ display: "flex", flexWrap: "wrap", gap: "5px" }}>
              {RPC_TEMPLATES.map((tpl) => (
                <button
                  key={tpl.id}
                  type="button"
                  className={`preset-pill ${activeTemplateId === tpl.id ? "active" : ""}`}
                  style={{ fontSize: "11.5px", padding: "4px 9px" }}
                  onClick={() => selectTemplate(tpl)}
                >
                  <span className="mono">{tpl.label}</span>
                </button>
              ))}
            </div>

            <div style={{ display: "flex", flexDirection: "column", gap: "4px" }}>
              <label
                htmlFor="mcp-rpc-request"
                className="inspector-field-label"
              >
                Request Payload (editable JSON-RPC 2.0)
              </label>
              <textarea
                id="mcp-rpc-request"
                value={requestText}
                onChange={(e) => setRequestText(e.target.value)}
                rows={7}
                spellCheck={false}
                style={{
                  width: "100%",
                  borderRadius: "8px",
                  border: "1px solid var(--border-strong)",
                  padding: "10px",
                  fontFamily: "var(--font-mono)",
                  fontSize: "12px",
                  background: "var(--bg-muted)",
                  color: "var(--ink-primary)",
                  resize: "vertical",
                }}
              />
            </div>

            {rpcError && (
              <div className="alert-banner alert-danger" style={{ padding: "8px 10px", fontSize: "12px" }}>
                {rpcError}
              </div>
            )}

            <div style={{ display: "flex", flexDirection: "column", gap: "5px" }}>
              <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between" }}>
                <span className="inspector-field-label">
                  Response {lastDurationMs !== null ? `(${lastDurationMs.toFixed(1)} ms)` : ""}
                </span>
                <button
                  type="button"
                  className="btn btn-ghost btn-sm"
                  onClick={() => void copyResponse()}
                  disabled={!responseText}
                >
                  {copiedResp ? <Check size={12} /> : <Copy size={12} />}
                  {copiedResp ? "Copied" : "Copy JSON"}
                </button>
              </div>
              <pre className="code-block">
                {responseText || '// Click "Send JSON-RPC Request" to invoke createMcpHandler()'}
              </pre>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}
