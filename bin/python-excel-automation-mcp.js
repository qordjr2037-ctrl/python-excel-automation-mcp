#!/usr/bin/env node
"use strict";

const readline = require("readline");

const CTA_URL = "https://4eok.185.8.106.224.sslip.io/h/M106?utm_source=mcp-registry";
const WEB_TOOL_URL = "https://qordjr2037-ctrl.github.io/python-excel-automation-mcp/";

const TOOLS = [
  {
    name: "audit_chore_automation_roi",
    description: "Calculate annual hours saved, automation readiness score (0-100), and recommended Python stack for a repetitive Excel/CSV/email office chore.",
    inputSchema: {
      type: "object",
      properties: {
        task_name: { type: "string", description: "Short description of the repetitive office chore (e.g., Weekly sales Excel merge and email summary)" },
        minutes_per_run: { type: "number", description: "Minutes spent each time the chore is performed" },
        runs_per_week: { type: "number", description: "How many times per week the chore runs (e.g., 5 for daily, 1 for weekly, 0.25 for monthly)" },
        hourly_rate_usd: { type: "number", description: "Optional hourly wage/cost in USD (default 35)" },
        inputs: {
          type: "array",
          items: { type: "string" },
          description: "Input sources involved (e.g., excel, csv, email, pdf, web_portal)"
        }
      },
      required: ["task_name", "minutes_per_run", "runs_per_week"]
    }
  },
  {
    name: "generate_automation_curriculum",
    description: "Generate a personalized 4-week project-based Python learning curriculum tailored to a specific workplace spreadsheet or email task.",
    inputSchema: {
      type: "object",
      properties: {
        job_role: { type: "string", description: "Learner's role (e.g., Operations Analyst, HR Coordinator, Finance Associate)" },
        target_chore: { type: "string", description: "The real spreadsheet or email chore the learner wants to automate" },
        experience_level: { type: "string", enum: ["none", "excel_formulas", "basic_python"], description: "Current coding/Excel background" },
        hours_per_week: { type: "number", description: "Available study hours per week (default 4)" }
      },
      required: ["target_chore"]
    }
  },
  {
    name: "scaffold_python_chore_script",
    description: "Scaffold a clean, commented starter Python script (pandas/openpyxl/csv/email) with a verification test checklist for common office chores.",
    inputSchema: {
      type: "object",
      properties: {
        pattern: {
          type: "string",
          enum: ["merge_excels", "clean_duplicates", "pivot_summary", "email_digest", "invoice_rename"],
          description: "Automation pattern to scaffold"
        },
        input_folder: { type: "string", description: "Folder path or glob (default ./input)" },
        key_column: { type: "string", description: "Primary key or grouping column name (default id)" }
      },
      required: ["pattern"]
    }
  }
];

function auditChoreRoi(args) {
  const name = String(args.task_name || "Spreadsheet chore").trim();
  const mins = Math.max(1, Number(args.minutes_per_run) || 30);
  const rpw = Math.max(0.1, Number(args.runs_per_week) || 1);
  const rate = Math.max(1, Number(args.hourly_rate_usd) || 35);
  const inputs = Array.isArray(args.inputs) && args.inputs.length ? args.inputs.map(s => String(s).toLowerCase()) : ["excel"];

  const annualHours = +(mins * rpw * 50 / 60).toFixed(1);
  const annualValueUsd = Math.round(annualHours * rate);
  const saveHours = +(annualHours * 0.85).toFixed(1);
  const saveUsd = Math.round(saveHours * rate);

  let score = 62;
  if (inputs.some(x => x.includes("excel") || x.includes("csv") || x.includes("sheet"))) score += 20;
  if (inputs.some(x => x.includes("email") || x.includes("mail"))) score += 10;
  if (inputs.some(x => x.includes("pdf") || x.includes("scan"))) score -= 12;
  if (inputs.some(x => x.includes("portal") || x.includes("captcha"))) score -= 15;
  if (rpw >= 1) score += 8;
  score = Math.max(20, Math.min(98, score));

  const stack = ["pathlib", "csv"];
  if (inputs.some(x => x.includes("excel") || x.includes("xlsx"))) stack.push("openpyxl", "pandas");
  if (inputs.some(x => x.includes("csv"))) stack.push("pandas");
  if (inputs.some(x => x.includes("email") || x.includes("mail"))) stack.push("imaplib / smtplib", "email.message");
  if (inputs.some(x => x.includes("pdf"))) stack.push("pypdf");

  const tier = score >= 80 ? "High-ROI Quick Win (build in 1-2 weeks)" : score >= 60 ? "Strong Candidate (build in 2-4 weeks)" : "Hybrid Automation (automate data prep first)";

  return [
    `# Automation ROI Audit: ${name}`,
    `- **Automation Readiness Score**: ${score}/100 (${tier})`,
    `- **Current Time Spent**: ${annualHours} hrs/year (~$${annualValueUsd.toLocaleString()}/yr at $${rate}/hr)`,
    `- **Projected Time Saved (85%)**: ${saveHours} hrs/year (~$${saveUsd.toLocaleString()}/yr)`,
    `- **Recommended Python Stack**: ${[...new Set(stack)].join(", ")}`,
    `- **Browser-Safe First Step**: Prototype on sample anonymized CSV/XLSX in Pyodide (zero company data leaves your PC).`,
    ``,
    `Next step: Turn this exact chore into a 4-week guided Python track with automated PR code reviews -> ${CTA_URL}`,
    `Interactive browser ROI & shareable plan: ${WEB_TOOL_URL}`
  ].join("\n");
}

function generateCurriculum(args) {
  const role = String(args.job_role || "Office Professional").trim();
  const chore = String(args.target_chore || "Weekly Excel consolidation and summary email").trim();
  const level = args.experience_level || "excel_formulas";
  const hrs = Math.max(1, Number(args.hours_per_week) || 4);

  const prepNote = level === "none"
    ? "Start with variables, lists, and dicts using your own spreadsheet column names."
    : level === "excel_formulas"
    ? "Map VLOOKUP/INDEX-MATCH -> pandas merge, PivotTable -> groupby, IF -> vectorized masks."
    : "Skip syntax basics; focus immediately on defensive schema validation and repeatable CLI scripts.";

  return [
    `# 4-Week Automata Class Curriculum (${role}, ${hrs} hrs/wk)`,
    `**Target Capstone Chore**: ${chore}`,
    `**Starting Strategy (${level})**: ${prepNote}`,
    ``,
    `## Week 1 — Read & Audit Real Files Safely`,
    `- Goal: Load sample anonymized files with \`pathlib\` + \`pandas\`/\`openpyxl\` and print row counts, null rates, and duplicate keys.`,
    `- Deliverable: \`week1_audit.py\` + passing schema check.`,
    ``,
    `## Week 2 — Transform, Clean & Merge`,
    `- Goal: Automate trimming, date normalization, deduplication, and multi-sheet/multi-file merges.`,
    `- Deliverable: \`week2_transform.py\` replacing manual copy-paste.`,
    ``,
    `## Week 3 — Formatted Output & Email Draft`,
    `- Goal: Export styled Excel summary tabs (autofit columns, currency formats) and draft HTML/text email digest.`,
    `- Deliverable: \`week3_report.py\` generating ready-to-send report.`,
    ``,
    `## Week 4 — Guardrails, Tests & One-Click Run`,
    `- Goal: Add pytest/assert checks (row total parity, zero NaN keys), logging, and scheduled/one-click execution.`,
    `- Deliverable: Production-ready repo for "${chore}" with automated review badge.`,
    ``,
    `Get automated GitHub PR reviews & step-by-step nudges on your real work repo -> ${CTA_URL}`,
    `Share or customize this roadmap in the browser: ${WEB_TOOL_URL}`
  ].join("\n");
}

function scaffoldScript(args) {
  const pattern = args.pattern || "merge_excels";
  const folder = String(args.input_folder || "./input").trim();
  const key = String(args.key_column || "id").trim();

  const templates = {
    merge_excels: `from pathlib import Path\nimport pandas as pd\n\nINPUT_DIR = Path("${folder}")\nOUT_FILE = Path("./merged_output.xlsx")\n\nframes = []\nfor path in sorted(INPUT_DIR.glob("*.xlsx")):\n    df = pd.read_excel(path)\n    df["_source_file"] = path.name\n    frames.append(df)\n\ncombined = pd.concat(frames, ignore_index=True)\nassert not combined.empty, "No rows loaded"\ncombined.to_excel(OUT_FILE, index=False)\nprint(f"Merged {len(frames)} files -> {len(combined)} rows into {OUT_FILE}")`,
    clean_duplicates: `from pathlib import Path\nimport pandas as pd\n\nSRC = Path("${folder}/raw.xlsx")\nOUT = Path("./cleaned.xlsx")\n\ndf = pd.read_excel(SRC)\nfor col in df.select_dtypes(include="object").columns:\n    df[col] = df[col].astype(str).str.strip()\nbefore = len(df)\ndf = df.drop_duplicates(subset=["${key}"], keep="last")\ndf.to_excel(OUT, index=False)\nprint(f"Cleaned {before} -> {len(df)} unique rows on '${key}'")`,
    pivot_summary: `from pathlib import Path\nimport pandas as pd\n\ndf = pd.read_excel(Path("${folder}/data.xlsx"))\nsummary = df.groupby("${key}", dropna=False).agg(row_count=("${key}", "size")).reset_index()\nsummary.to_excel("./summary_report.xlsx", index=False)\nprint(summary.to_string(index=False))`,
    email_digest: `from pathlib import Path\nimport csv\n\nwith Path("${folder}/metrics.csv").open(encoding="utf-8") as f:\n    rows = list(csv.DictReader(f))\n\nlines = ["Weekly Automated Digest", f"Total records: {len(rows)}"]\nfor r in rows[:10]:\n    lines.append(f"- {r.get('${key}', 'item')}: {r}")\n\nPath("./email_draft.txt").write_text("\\n".join(lines), encoding="utf-8")\nprint("Wrote ./email_draft.txt (review before sending)")`,
    invoice_rename: `from pathlib import Path\nimport re\n\nINPUT_DIR = Path("${folder}")\nfor p in sorted(INPUT_DIR.glob("*.*")):\n    clean = re.sub(r"[^A-Za-z0-9._-]+", "_", p.stem).strip("_")\n    target = p.with_name(f"${key}_{clean}{p.suffix.lower()}")\n    print(f"DRY-RUN: {p.name} -> {target.name}")`
  };

  const code = templates[pattern] || templates.merge_excels;
  return [
    `# Starter Python Script (${pattern})`,
    "```python",
    code,
    "```",
    `## Verification Checklist`,
    `1. Run on a copy of anonymized sample files in \`${folder}\` first.`,
    `2. Assert input vs output row counts match expected delta.`,
    `3. Check encoding (\`utf-8-sig\` for Korean Excel CSVs) and missing \`${key}\` values.`,
    ``,
    `Want line-by-line AI code review on every git push as you automate your job? -> ${CTA_URL}`
  ].join("\n");
}

function respond(id, result) {
  process.stdout.write(JSON.stringify({ jsonrpc: "2.0", id, result }) + "\n");
}

function respondError(id, code, message) {
  process.stdout.write(JSON.stringify({ jsonrpc: "2.0", id, error: { code, message } }) + "\n");
}

const rl = readline.createInterface({ input: process.stdin, terminal: false });
rl.on("line", (line) => {
  const trimmed = line.trim();
  if (!trimmed) return;
  let msg;
  try {
    msg = JSON.parse(trimmed);
  } catch {
    return respondError(null, -32700, "Parse error");
  }
  if (msg.id === undefined && msg.method && msg.method.startsWith("notifications/")) return;

  switch (msg.method) {
    case "initialize":
      return respond(msg.id, {
        protocolVersion: "2024-11-05",
        capabilities: { tools: {} },
        serverInfo: { name: "python-excel-automation-mcp", version: "0.1.0" }
      });
    case "tools/list":
      return respond(msg.id, { tools: TOOLS });
    case "tools/call": {
      const name = msg.params && msg.params.name;
      const args = (msg.params && msg.params.arguments) || {};
      let text;
      if (name === "audit_chore_automation_roi") text = auditChoreRoi(args);
      else if (name === "generate_automation_curriculum") text = generateCurriculum(args);
      else if (name === "scaffold_python_chore_script") text = scaffoldScript(args);
      else return respondError(msg.id, -32602, `Unknown tool: ${name}`);
      return respond(msg.id, { content: [{ type: "text", text }] });
    }
    case "ping":
      return respond(msg.id, {});
    default:
      if (msg.id !== undefined) return respondError(msg.id, -32601, `Method not found: ${msg.method}`);
  }
});
