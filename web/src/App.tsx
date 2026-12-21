import { useState } from "react";
import {
  FileSpreadsheet,
  GitCompareArrows,
  FlaskConical,
  PlugZap,
} from "lucide-react";
import { SanityWorkbench } from "./components/SanityWorkbench";
import { DigestWorkbench } from "./components/DigestWorkbench";
import { EvalWorkbench } from "./components/EvalWorkbench";
import { McpDrawer } from "./components/McpDrawer";

type ActiveTab = "sanity" | "digest" | "evals";

export function App() {
  const [activeTab, setActiveTab] = useState<ActiveTab>("sanity");
  const [visitedTabs, setVisitedTabs] = useState<Record<ActiveTab, boolean>>({
    sanity: true,
    digest: false,
    evals: false,
  });
  const [mcpOpen, setMcpOpen] = useState<boolean>(false);

  const selectTab = (tab: ActiveTab) => {
    setActiveTab(tab);
    setVisitedTabs((prev) => (prev[tab] ? prev : { ...prev, [tab]: true }));
  };

  return (
    <>
      <header className="app-header">
        <div className="app-header-inner">
          <div className="brand-group">
            <div className="brand-mark" aria-hidden="true">
              <svg width="20" height="20" viewBox="0 0 24 24" fill="none">
                <rect
                  x="3"
                  y="4"
                  width="18"
                  height="16"
                  rx="2.5"
                  stroke="currentColor"
                  strokeWidth="1.9"
                />
                <path d="M3 9.5H21" stroke="currentColor" strokeWidth="1.6" />
                <path d="M9.5 9.5V20" stroke="currentColor" strokeWidth="1.6" />
                <path
                  d="M12.5 14.7L14.5 16.7L18.5 12.4"
                  stroke="#93c5fd"
                  strokeWidth="2.1"
                  strokeLinecap="round"
                  strokeLinejoin="round"
                />
              </svg>
            </div>
            <div className="brand-text">
              <div className="brand-title-row">
                <span className="brand-name">TieCheck</span>
                <span className="brand-version-pill">v1.0.0</span>
              </div>
              <span className="brand-subtitle">
                Deterministic verifier for Aleph&rsquo;s open Claude FP&amp;A Skills
              </span>
            </div>
          </div>

          <nav className="nav-tabs" aria-label="TieCheck Workbenches">
            <button
              type="button"
              className={`nav-tab ${activeTab === "sanity" ? "active" : ""}`}
              onClick={() => selectTab("sanity")}
            >
              <span className="nav-tab-index">1.</span>
              <FileSpreadsheet size={15} />
              Model Sanity Auditor
            </button>
            <button
              type="button"
              className={`nav-tab ${activeTab === "digest" ? "active" : ""}`}
              onClick={() => selectTab("digest")}
            >
              <span className="nav-tab-index">2.</span>
              <GitCompareArrows size={15} />
              Budget Change Digest
            </button>
            <button
              type="button"
              className={`nav-tab ${activeTab === "evals" ? "active" : ""}`}
              onClick={() => selectTab("evals")}
            >
              <span className="nav-tab-index">3.</span>
              <FlaskConical size={15} />
              48-Case Eval Harness
            </button>
          </nav>

          <div className="header-actions">
            <button
              type="button"
              className="btn btn-mcp"
              onClick={() => setMcpOpen(true)}
            >
              <PlugZap size={14} />
              MCP Contract
            </button>
          </div>
        </div>
      </header>

      <main className="app-main">
        <div style={{ display: activeTab === "sanity" ? "block" : "none" }}>
          <SanityWorkbench />
        </div>
        {visitedTabs.digest && (
          <div style={{ display: activeTab === "digest" ? "block" : "none" }}>
            <DigestWorkbench />
          </div>
        )}
        {visitedTabs.evals && (
          <div style={{ display: activeTab === "evals" ? "block" : "none" }}>
            <EvalWorkbench />
          </div>
        )}
      </main>

      <footer className="app-footer">
        <div className="app-footer-inner">
          <span>
            Independent engineering prototype by <strong>Robin Zhong</strong>. Not affiliated with Aleph Labs, Inc. Built against Aleph&rsquo;s public{" "}
            <span className="mono">model-sanity-checker v1.0.0</span> and{" "}
            <span className="mono">budget-change-digest v1.0.0</span> specifications.
          </span>
          <span className="mono" style={{ fontSize: "11px" }}>
            100% client-side deterministic engine &middot; Zero external LLM calls
          </span>
        </div>
      </footer>

      <McpDrawer open={mcpOpen} onClose={() => setMcpOpen(false)} />
    </>
  );
}
