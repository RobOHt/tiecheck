export interface McpToolDefinition {
  name: "tiecheck_audit_workbook" | "tiecheck_diff_budgets" | "tiecheck_run_evals";
  description: string;
  alignsWithAlephTool:
    | "evaluate_aleph_function"
    | "compare_spreadsheet_versions"
    | "run_checks";
  inputSchema: {
    type: "object";
    properties: Record<string, unknown>;
    required?: string[];
    additionalProperties?: boolean;
  };
}

export interface JsonRpcRequest {
  jsonrpc: "2.0";
  id: number | string;
  method: string;
  params?: Record<string, unknown>;
}

export interface McpHandlerDeps {
  audit: (args?: Record<string, unknown>) => unknown;
  diff: (args?: Record<string, unknown>) => unknown;
  evals: (args?: Record<string, unknown>) => unknown;
}

export const TIECHECK_MCP_TOOLS: McpToolDefinition[] = [
  {
    name: "tiecheck_audit_workbook",
    description:
      "Run Aleph's deterministic model-sanity-checker v1.0.0 audit across formulas, cached values, buried hardcodes, ties & totals, cross-tab consistency, and hygiene.",
    alignsWithAlephTool: "evaluate_aleph_function",
    inputSchema: {
      type: "object",
      properties: {
        presetId: {
          type: "string",
          description: "Optional fixture preset identifier to audit.",
        },
        filePath: {
          type: "string",
          description: "Optional path to an .xlsx/.xlsm/.csv workbook to inspect.",
        },
        includeMarkdown: {
          type: "boolean",
          description: "Whether to include the formatted 6-block Markdown report.",
          default: true,
        },
      },
      additionalProperties: false,
    },
  },
  {
    name: "tiecheck_diff_budgets",
    description:
      "Run Aleph's deterministic budget-change-digest v1.0.0 diff: 4-tier identity alignment, exact-tying key-metric bridge, strict non-hallucination attribution gate, and cross-round open-item escalation.",
    alignsWithAlephTool: "compare_spreadsheet_versions",
    inputSchema: {
      type: "object",
      properties: {
        presetId: {
          type: "string",
          enum: ["fy27-v3-v4", "restructure-stop", "no-attribution-log"],
          description: "Fixture preset identifier to diff.",
        },
        keyMetric: {
          type: "string",
          enum: ["EBITDA", "Operating Income", "Total OpEx"],
          description: "Reported key metric to bridge from version A to version B.",
        },
        confirmedRenames: {
          type: "object",
          additionalProperties: { type: "string" },
          description: "Optional confirmed Tier-4 rename overrides mapping version A name to version B name.",
        },
      },
      additionalProperties: false,
    },
  },
  {
    name: "tiecheck_run_evals",
    description:
      "Execute TieCheck's deterministic FP&A skill evaluation suite comparing TieCheck against values-only/positional and permissive-unverified baselines, including shuffle-invariance checks.",
    alignsWithAlephTool: "run_checks",
    inputSchema: {
      type: "object",
      properties: {
        track: {
          type: "string",
          enum: ["all", "model-sanity-checker", "budget-change-digest"],
          description: "Optional filter for which evaluation track to execute.",
          default: "all",
        },
      },
      additionalProperties: false,
    },
  },
];

/**
 * Create a lightweight JSON-RPC 2.0 MCP request handler supporting
 * `initialize`, `tools/list`, and `tools/call`.
 */
export function createMcpHandler(
  deps: McpHandlerDeps
): (req: JsonRpcRequest) => Record<string, unknown> {
  return (req: JsonRpcRequest): Record<string, unknown> => {
    const id = req.id;

    if (req.method === "initialize") {
      return {
        jsonrpc: "2.0",
        id,
        result: {
          protocolVersion: "2024-11-05",
          capabilities: {
            tools: {},
          },
          serverInfo: {
            name: "tiecheck-mcp",
            version: "1.0.0",
          },
        },
      };
    }

    if (req.method === "tools/list") {
      return {
        jsonrpc: "2.0",
        id,
        result: {
          tools: TIECHECK_MCP_TOOLS.map((tool) => ({
            name: tool.name,
            description: tool.description,
            alignsWithAlephTool: tool.alignsWithAlephTool,
            inputSchema: tool.inputSchema,
          })),
        },
      };
    }

    if (req.method === "tools/call") {
      const toolName = req.params?.name;
      const toolArgs =
        req.params?.arguments && typeof req.params.arguments === "object"
          ? (req.params.arguments as Record<string, unknown>)
          : undefined;

      try {
        let payload: unknown;
        if (toolName === "tiecheck_audit_workbook") {
          payload = deps.audit(toolArgs);
        } else if (toolName === "tiecheck_diff_budgets") {
          payload = deps.diff(toolArgs);
        } else if (toolName === "tiecheck_run_evals") {
          payload = deps.evals(toolArgs);
        } else {
          return {
            jsonrpc: "2.0",
            id,
            error: {
              code: -32602,
              message: `Unknown MCP tool: ${String(toolName)}`,
            },
          };
        }

        return {
          jsonrpc: "2.0",
          id,
          result: {
            content: [
              {
                type: "text",
                text:
                  typeof payload === "string"
                    ? payload
                    : JSON.stringify(payload, null, 2),
              },
            ],
            structuredContent: payload,
            isError: false,
          },
        };
      } catch (err) {
        return {
          jsonrpc: "2.0",
          id,
          error: {
            code: -32603,
            message: err instanceof Error ? err.message : String(err),
          },
        };
      }
    }

    return {
      jsonrpc: "2.0",
      id,
      error: {
        code: -32601,
        message: `Method not found: ${req.method}`,
      },
    };
  };
}
