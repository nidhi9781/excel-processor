import { useState } from "react";

const nodes = [
  {
    id: "start",
    label: "START",
    sublabel: "Excel Workbook Input",
    type: "terminal",
    color: "#1a1a2e",
    textColor: "#ffffff",
  },
  {
    id: "openpyxl",
    label: "OpenPyXL: Load Workbook",
    sublabel: "Load twice: data_only=False (formulas) + data_only=True (values)",
    type: "process",
    color: "#16213e",
    textColor: "#ffffff",
    tag: "OpenPyXL",
    tagColor: "#0f3460",
  },
  {
    id: "extract",
    label: "Extract All Cell Data",
    sublabel: "Value, formula, data type, row, column, font, color, format",
    type: "process",
    color: "#16213e",
    textColor: "#ffffff",
    tag: "OpenPyXL",
    tagColor: "#0f3460",
  },
  {
    id: "datatype_check",
    label: "Analyze Data Type Distribution",
    sublabel: "What % of cells are text vs numbers vs dates?",
    type: "decision",
    color: "#533483",
    textColor: "#ffffff",
    tag: "Pandas",
    tagColor: "#7b2d8b",
  },
  {
    id: "text_heavy",
    label: "Text-Heavy Sheet (>80% text)?",
    type: "branch",
    color: "#e94560",
    textColor: "#ffffff",
    yes: "llm_direct",
    no: "heuristics",
  },
  {
    id: "heuristics",
    label: "Apply Heuristics",
    sublabel: "Detect empty rows, header rows, row labels, table boundaries",
    type: "process",
    color: "#16213e",
    textColor: "#ffffff",
    tag: "Pandas",
    tagColor: "#7b2d8b",
  },
  {
    id: "validate",
    label: "Validate Detected Tables",
    sublabel: "Check: headers exist? rows consistent? labels unique? no huge gaps?",
    type: "process",
    color: "#16213e",
    textColor: "#ffffff",
    tag: "Pandas",
    tagColor: "#7b2d8b",
  },
  {
    id: "valid_check",
    label: "Validation Passed?",
    type: "branch",
    color: "#e94560",
    textColor: "#ffffff",
    yes: "structured",
    no: "llm_fallback",
  },
  {
    id: "llm_fallback",
    label: "LLM Fallback",
    sublabel: "Convert sheet to text representation, send to LLM with prompt to identify tables, headers, boundaries",
    type: "process",
    color: "#0f3460",
    textColor: "#ffffff",
    tag: "LLM",
    tagColor: "#e94560",
  },
  {
    id: "llm_direct",
    label: "LLM Direct Analysis",
    sublabel: "Skip heuristics — send raw text to LLM directly",
    type: "process",
    color: "#0f3460",
    textColor: "#ffffff",
    tag: "LLM",
    tagColor: "#e94560",
  },
  {
    id: "llm_parse",
    label: "Parse LLM JSON Response",
    sublabel: "Extract table boundaries, headers, row labels from JSON",
    type: "process",
    color: "#0f3460",
    textColor: "#ffffff",
    tag: "LLM",
    tagColor: "#e94560",
  },
  {
    id: "llm_validate",
    label: "LLM Response Valid?",
    type: "branch",
    color: "#e94560",
    textColor: "#ffffff",
    yes: "structured",
    no: "log_fail",
  },
  {
    id: "structured",
    label: "Build Structured Output",
    sublabel: "Tables with: title, headers, row labels, cell data (value + formula + metadata)",
    type: "process",
    color: "#1a472a",
    textColor: "#ffffff",
  },
  {
    id: "log_fail",
    label: "Log Failure & Flag Sheet",
    sublabel: "Record sheet name, reason, failure type — skip and continue",
    type: "process",
    color: "#7a0000",
    textColor: "#ffffff",
  },
  {
    id: "use_data",
    label: "Use Extracted Data Elsewhere",
    sublabel: "Query tables, pass to other systems, reference by cell address",
    type: "process",
    color: "#1a472a",
    textColor: "#ffffff",
  },
  {
    id: "end",
    label: "END",
    sublabel: "All sheets processed",
    type: "terminal",
    color: "#1a1a2e",
    textColor: "#ffffff",
  },
];

const flow = [
  { from: "start", to: "openpyxl" },
  { from: "openpyxl", to: "extract" },
  { from: "extract", to: "datatype_check" },
  { from: "datatype_check", to: "text_heavy" },
  { from: "text_heavy", to: "llm_direct", label: "YES" },
  { from: "text_heavy", to: "heuristics", label: "NO" },
  { from: "heuristics", to: "validate" },
  { from: "validate", to: "valid_check" },
  { from: "valid_check", to: "structured", label: "YES" },
  { from: "valid_check", to: "llm_fallback", label: "NO" },
  { from: "llm_fallback", to: "llm_parse" },
  { from: "llm_direct", to: "llm_parse" },
  { from: "llm_parse", to: "llm_validate" },
  { from: "llm_validate", to: "structured", label: "YES" },
  { from: "llm_validate", to: "log_fail", label: "NO" },
  { from: "structured", to: "use_data" },
  { from: "use_data", to: "end" },
  { from: "log_fail", to: "end" },
];

const scenarios = [
  {
    icon: "📊",
    title: "Mixed Data (numbers + text)",
    path: "OpenPyXL → Pandas Heuristics → Validate → Output",
    color: "#16213e",
  },
  {
    icon: "📝",
    title: "All-Text Sheet",
    path: "OpenPyXL → Detect text-heavy → LLM Direct → Output",
    color: "#0f3460",
  },
  {
    icon: "🔀",
    title: "Merged Cells / Nested Headers",
    path: "OpenPyXL → Heuristics → Validation Fails → LLM Fallback → Output",
    color: "#533483",
  },
  {
    icon: "⚠️",
    title: "LLM Also Fails",
    path: "OpenPyXL → Heuristics → LLM → Log & Flag → Skip Sheet",
    color: "#7a0000",
  },
];

const NodeBox = ({ node }) => {
  const [hovered, setHovered] = useState(false);
  const isTerminal = node.type === "terminal";
  const isBranch = node.type === "branch";
  const isDecision = node.type === "decision";

  return (
    <div
      onMouseEnter={() => setHovered(true)}
      onMouseLeave={() => setHovered(false)}
      style={{
        background: node.color,
        color: node.textColor,
        borderRadius: isBranch ? "8px" : isTerminal ? "32px" : "8px",
        padding: isBranch ? "12px 20px" : "14px 20px",
        minWidth: 280,
        maxWidth: 380,
        margin: "0 auto",
        boxShadow: hovered
          ? "0 0 0 2px #e94560, 0 8px 32px rgba(0,0,0,0.4)"
          : "0 4px 16px rgba(0,0,0,0.3)",
        transform: hovered ? "translateY(-2px)" : "none",
        transition: "all 0.2s ease",
        cursor: "default",
        border: isBranch ? "2px solid #e94560" : "1px solid rgba(255,255,255,0.08)",
        position: "relative",
      }}
    >
      {node.tag && (
        <div
          style={{
            position: "absolute",
            top: -10,
            right: 12,
            background: node.tagColor,
            color: "#fff",
            fontSize: 10,
            fontWeight: 700,
            letterSpacing: 1.2,
            padding: "2px 8px",
            borderRadius: 4,
            textTransform: "uppercase",
          }}
        >
          {node.tag}
        </div>
      )}
      <div style={{ fontWeight: 700, fontSize: isBranch ? 13 : 14, marginBottom: node.sublabel ? 4 : 0 }}>
        {isBranch ? "◆  " : ""}{node.label}
      </div>
      {node.sublabel && (
        <div style={{ fontSize: 11, opacity: 0.75, lineHeight: 1.5 }}>{node.sublabel}</div>
      )}
    </div>
  );
};

const Arrow = ({ label, direction = "down" }) => (
  <div style={{ display: "flex", flexDirection: "column", alignItems: "center", margin: "4px 0" }}>
    {label && (
      <div style={{
        fontSize: 10,
        fontWeight: 700,
        color: label === "YES" ? "#4ade80" : label === "NO" ? "#f87171" : "#94a3b8",
        letterSpacing: 1,
        marginBottom: 2,
      }}>
        {label}
      </div>
    )}
    <div style={{ color: "#475569", fontSize: 18, lineHeight: 1 }}>↓</div>
  </div>
);

const BranchArrows = ({ yesLabel = "YES", noLabel = "NO" }) => (
  <div style={{ display: "flex", justifyContent: "center", gap: 60, margin: "4px 0 0 0" }}>
    <div style={{ display: "flex", flexDirection: "column", alignItems: "center" }}>
      <div style={{ fontSize: 10, fontWeight: 700, color: "#f87171", letterSpacing: 1 }}>{noLabel} →</div>
    </div>
    <div style={{ display: "flex", flexDirection: "column", alignItems: "center" }}>
      <div style={{ fontSize: 10, fontWeight: 700, color: "#4ade80", letterSpacing: 1 }}>↓ {yesLabel}</div>
    </div>
  </div>
);

export default function App() {
  return (
    <div style={{
      minHeight: "100vh",
      background: "#0a0a14",
      fontFamily: "'Inter', 'Segoe UI', sans-serif",
      padding: "32px 16px",
      color: "#e2e8f0",
    }}>
      {/* Header */}
      <div style={{ textAlign: "center", marginBottom: 40 }}>
        <div style={{ fontSize: 11, letterSpacing: 3, color: "#e94560", textTransform: "uppercase", marginBottom: 8 }}>
          Excel Automation Pipeline
        </div>
        <h1 style={{ fontSize: 26, fontWeight: 800, margin: 0, color: "#f8fafc" }}>
          Processing Flow: OpenPyXL → Pandas → LLM
        </h1>
        <p style={{ fontSize: 13, color: "#64748b", marginTop: 8 }}>
          No user interaction · Fully automated · Graceful degradation
        </p>
      </div>

      {/* Legend */}
      <div style={{ display: "flex", justifyContent: "center", gap: 20, marginBottom: 36, flexWrap: "wrap" }}>
        {[
          { color: "#0f3460", label: "OpenPyXL" },
          { color: "#7b2d8b", label: "Pandas" },
          { color: "#e94560", label: "LLM" },
          { color: "#1a472a", label: "Output" },
          { color: "#7a0000", label: "Failure" },
        ].map(({ color, label }) => (
          <div key={label} style={{ display: "flex", alignItems: "center", gap: 6 }}>
            <div style={{ width: 12, height: 12, borderRadius: 3, background: color }} />
            <span style={{ fontSize: 12, color: "#94a3b8" }}>{label}</span>
          </div>
        ))}
      </div>

      {/* Main Flowchart */}
      <div style={{ maxWidth: 480, margin: "0 auto" }}>

        <NodeBox node={nodes.find(n => n.id === "start")} />
        <Arrow />
        <NodeBox node={nodes.find(n => n.id === "openpyxl")} />
        <Arrow />
        <NodeBox node={nodes.find(n => n.id === "extract")} />
        <Arrow />
        <NodeBox node={nodes.find(n => n.id === "datatype_check")} />
        <Arrow />
        <NodeBox node={nodes.find(n => n.id === "text_heavy")} />

        {/* Branch: text_heavy */}
        <div style={{ display: "flex", gap: 16, marginTop: 8, alignItems: "flex-start", justifyContent: "center" }}>
          {/* NO branch → heuristics */}
          <div style={{ display: "flex", flexDirection: "column", alignItems: "center", flex: 1 }}>
            <div style={{ fontSize: 10, fontWeight: 700, color: "#4ade80", marginBottom: 4 }}>↓ NO</div>
            <NodeBox node={nodes.find(n => n.id === "heuristics")} />
            <Arrow />
            <NodeBox node={nodes.find(n => n.id === "validate")} />
            <Arrow />
            <NodeBox node={nodes.find(n => n.id === "valid_check")} />
            <div style={{ display: "flex", gap: 12, marginTop: 8, justifyContent: "center" }}>
              {/* valid_check NO → llm_fallback */}
              <div style={{ display: "flex", flexDirection: "column", alignItems: "center" }}>
                <div style={{ fontSize: 10, fontWeight: 700, color: "#f87171", marginBottom: 4 }}>↓ NO</div>
                <NodeBox node={nodes.find(n => n.id === "llm_fallback")} />
              </div>
            </div>
          </div>

          {/* YES branch → llm_direct */}
          <div style={{ display: "flex", flexDirection: "column", alignItems: "center", flex: 1 }}>
            <div style={{ fontSize: 10, fontWeight: 700, color: "#f87171", marginBottom: 4 }}>↓ YES</div>
            <NodeBox node={nodes.find(n => n.id === "llm_direct")} />
          </div>
        </div>

        {/* LLM parse converges */}
        <div style={{ textAlign: "center", margin: "8px 0 0 0", fontSize: 11, color: "#475569" }}>
          ↓ both paths converge
        </div>
        <Arrow />
        <NodeBox node={nodes.find(n => n.id === "llm_parse")} />
        <Arrow />
        <NodeBox node={nodes.find(n => n.id === "llm_validate")} />

        {/* Branch: llm_validate */}
        <div style={{ display: "flex", gap: 16, marginTop: 8, alignItems: "flex-start", justifyContent: "center" }}>
          <div style={{ display: "flex", flexDirection: "column", alignItems: "center", flex: 1 }}>
            <div style={{ fontSize: 10, fontWeight: 700, color: "#4ade80", marginBottom: 4 }}>↓ YES</div>
            <NodeBox node={nodes.find(n => n.id === "structured")} />
            <Arrow />
            <NodeBox node={nodes.find(n => n.id === "use_data")} />
          </div>
          <div style={{ display: "flex", flexDirection: "column", alignItems: "center", flex: 1 }}>
            <div style={{ fontSize: 10, fontWeight: 700, color: "#f87171", marginBottom: 4 }}>↓ NO</div>
            <NodeBox node={nodes.find(n => n.id === "log_fail")} />
          </div>
        </div>

        {/* valid YES path also goes to structured */}
        <div style={{ textAlign: "center", margin: "8px 0 0 0", fontSize: 11, color: "#475569" }}>
          ↓ all paths end
        </div>
        <Arrow />
        <NodeBox node={nodes.find(n => n.id === "end")} />
      </div>

      {/* Scenario Summary */}
      <div style={{ maxWidth: 600, margin: "48px auto 0" }}>
        <div style={{ fontSize: 11, letterSpacing: 2, color: "#e94560", textTransform: "uppercase", marginBottom: 16, textAlign: "center" }}>
          Common Scenarios
        </div>
        <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
          {scenarios.map(s => (
            <div key={s.title} style={{
              background: s.color,
              borderRadius: 8,
              padding: "12px 16px",
              border: "1px solid rgba(255,255,255,0.06)",
            }}>
              <div style={{ fontWeight: 700, fontSize: 13, marginBottom: 4 }}>{s.icon} {s.title}</div>
              <div style={{ fontSize: 11, color: "#94a3b8", fontFamily: "monospace" }}>{s.path}</div>
            </div>
          ))}
        </div>
      </div>

      <div style={{ textAlign: "center", marginTop: 40, fontSize: 11, color: "#334155" }}>
        Hover over nodes to highlight · No user interaction required at any step
      </div>
    </div>
  );
}
