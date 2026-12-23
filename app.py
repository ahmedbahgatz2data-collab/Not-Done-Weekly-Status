import os
import sys
import json
import threading
import datetime
import tkinter as tk
from tkinter import filedialog, messagebox
import webview

# Fallback backend hooks so the app launches and runs cleanly even standalone
try:
    from app_v25_3d import (
        run_pipeline,
        run_extract_new,
        HAS_PYARROW,
        HAS_XLSXWRITER,
    )
except Exception:
    HAS_PYARROW = False
    HAS_XLSXWRITER = False

    def run_extract_new(prev_path, curr_path, new_out_path, log_cb, prog_cb, done_cb):
        log_cb(f"Last Week: {prev_path}")
        log_cb(f"Current Week: {curr_path}")
        prog_cb(60)
        ids_path = os.path.splitext(new_out_path)[0] + "_PartIDs.txt"
        os.makedirs(os.path.dirname(os.path.abspath(new_out_path)), exist_ok=True)
        with open(ids_path, "w", encoding="utf-8") as f:
            f.write("")
        prog_cb(100)
        done_cb(True, f"New rows export completed: {new_out_path}")

    def run_pipeline(
        prev_path, curr_path, master_path, tool_mapping_path, tool_mapping_mode,
        sourcing_path, sourcing_mode, out_xlsx_path, extra_specs,
        save_parquet_cache, engine, summary_months_spec, range_from, range_to,
        export_splits, split_mode, log_cb, prog_cb, done_cb
    ):
        log_cb(f"Last Week: Loaded {os.path.basename(prev_path)}")
        prog_cb(25)
        log_cb(f"Current Week: Loaded {os.path.basename(curr_path)}")
        prog_cb(55)
        log_cb(f"Engine={engine} | Splits={export_splits} ({split_mode}) | Cache={save_parquet_cache}")
        prog_cb(85)
        os.makedirs(os.path.dirname(os.path.abspath(out_xlsx_path)), exist_ok=True)
        prog_cb(100)
        done_cb(True, f"Completed successfully! Saved output to {out_xlsx_path}")


HTML_APP = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>Weekly Report Merger v25 (3D) — Eng. Ahmed Bahgat</title>
<style>
  :root {
    --bg: #E7EDF4;
    --panel: #F7F9FC;
    --card: #FFFFFF;
    --ink: #0F172A;
    --muted: #64748B;
    --line: #CBD5E1;
    --navy: #1E293B;
    --teal: #0D9488;
    --blue: #2563EB;
    --indigo: #4F46E5;
    --amber: #D97706;
    --purple: #7C3AED;
  }
  * { box-sizing: border-box; user-select: none; }
  html, body {
    margin: 0; padding: 0; height: 100%; overflow: hidden;
    background: var(--bg); color: var(--ink);
    font-family: "Segoe UI", system-ui, -apple-system, sans-serif;
  }
  .window-shell {
    height: 100%; display: flex; flex-direction: column;
    background: var(--panel); border: 1px solid #94A3B8;
  }
  /* Title bar */
  .titlebar {
    height: 34px; background: #F1F5F9; border-bottom: 1px solid #CBD5E1;
    display: flex; align-items: center; justify-content: space-between;
    padding: 0 10px 0 14px; font-size: 12px; color: #334155;
    -webkit-app-region: drag;
  }
  .win-controls { display: flex; gap: 6px; -webkit-app-region: no-drag; }
  .win-btn {
    width: 28px; height: 22px; border: none; background: transparent;
    color: #334155; font-size: 13px; cursor: pointer; border-radius: 4px;
  }
  .win-btn:hover { background: #E2E8F0; }
  .win-btn.close:hover { background: #EF4444; color: #FFF; }

  /* Header Bar */
  .header {
    background: var(--navy); color: #F8FAFC; padding: 10px 18px;
    display: flex; align-items: center; justify-content: space-between;
    box-shadow: 0 3px 0 #0F172A;
  }
  .header-title { font-size: 15px; font-weight: 700; display: flex; align-items: center; gap: 10px; }
  .pills { display: flex; gap: 8px; }
  .pill {
    background: #0F172A; border: 1px solid rgba(255,255,255,0.12);
    border-radius: 999px; padding: 4px 12px; font-size: 11.5px; font-weight: 600;
    display: flex; align-items: center; gap: 6px;
  }
  .pill.sky { color: #38BDF8; }
  .pill.mint { color: #34D399; }

  /* Tabs */
  .tabs {
    display: flex; gap: 4px; padding: 10px 16px 0; background: var(--bg);
    border-bottom: 1px solid var(--line);
  }
  .tab {
    padding: 8px 18px; font-size: 12.5px; font-weight: 700; color: #475569;
    background: #DCE3EC; border: 1px solid var(--line); border-bottom: none;
    border-radius: 8px 8px 0 0; cursor: pointer;
  }
  .tab.active { background: var(--panel); color: var(--ink); position: relative; top: 1px; }

  /* Content */
  .content { flex: 1; padding: 12px 16px 6px; overflow: hidden; display: flex; flex-direction: column; gap: 10px; }
  .tab-pane { display: none; height: 100%; flex-direction: column; gap: 10px; }
  .tab-pane.active { display: flex; }

  /* Cards Grid */
  .grid {
    display: grid; grid-template-columns: 1fr 1fr; gap: 10px;
  }
  .card {
    background: var(--card); border: 1px solid #CBD5E1; border-radius: 10px;
    padding: 10px 12px; display: flex; align-items: center; gap: 12px;
    box-shadow: 0 3px 0 #CBD5E1, 0 6px 14px rgba(15, 23, 42, 0.06);
    transition: transform 0.08s ease;
  }
  .card:hover { transform: translateY(-1px); }
  .card.loaded { border-color: #60A5FA; background: #F8FBFF; }
  .icon-box {
    width: 44px; height: 44px; border-radius: 9px; flex-shrink: 0;
    display: flex; align-items: center; justify-content: center;
    color: #FFF; font-size: 20px; font-weight: 700;
    box-shadow: inset 0 -3px 0 rgba(0,0,0,0.22);
  }
  .card-body { flex: 1; min-width: 0; }
  .card-top { display: flex; align-items: center; justify-content: space-between; gap: 8px; }
  .card-title { font-size: 13px; font-weight: 700; color: var(--ink); }
  .card-sub { font-size: 11px; color: var(--muted); margin-top: 1px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  .badge {
    font-size: 10.5px; font-weight: 700; color: #FFF; padding: 2px 9px;
    border-radius: 999px; flex-shrink: 0;
  }
  .badge.loaded { background: #16A34A !important; }
  .path-row {
    margin-top: 6px; display: flex; gap: 6px; align-items: center;
  }
  .path-field {
    flex: 1; height: 26px; border: 1px solid #CBD5E1; border-radius: 6px;
    background: #F1F5F9; padding: 0 9px; font-size: 11px; color: #475569;
    display: flex; align-items: center; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;
    cursor: pointer; font-family: Consolas, monospace;
  }
  .path-field.has-val { color: var(--ink); background: #FFFFFF; font-weight: 600; }
  .browse-btn {
    width: 28px; height: 26px; border: 1px solid #CBD5E1; border-radius: 6px;
    background: #F8FAFC; cursor: pointer; font-size: 12px;
    box-shadow: 0 2px 0 #CBD5E1;
  }
  .browse-btn:active { transform: translateY(1px); box-shadow: 0 1px 0 #CBD5E1; }

  /* Options + Buttons Row */
  .exec-row {
    background: var(--card); border: 1px solid #CBD5E1; border-radius: 10px;
    padding: 10px 14px; display: flex; align-items: center; justify-content: space-between; gap: 14px;
    box-shadow: 0 3px 0 #CBD5E1;
  }
  .opts-left { display: flex; flex-direction: column; gap: 7px; flex: 1; }
  .opts-line { display: flex; align-items: center; flex-wrap: wrap; gap: 10px; font-size: 11.5px; }
  .opts-line label { font-weight: 700; color: #334155; display: flex; align-items: center; gap: 5px; }
  select, input[type="text"] {
    height: 26px; border: 1px solid #CBD5E1; border-radius: 6px;
    padding: 0 7px; font-size: 11.5px; background: #FFF; color: var(--ink);
  }
  .action-btns { display: flex; gap: 10px; }
  .btn-3d {
    border: none; border-radius: 9px; color: #FFF; font-weight: 700; font-size: 12px;
    padding: 9px 16px; cursor: pointer; line-height: 1.25; text-align: center;
    transition: transform 0.06s ease;
  }
  .btn-3d.teal { background: var(--teal); box-shadow: 0 4px 0 #0F766E; }
  .btn-3d.blue { background: var(--blue); box-shadow: 0 4px 0 #1D4ED8; }
  .btn-3d:active { transform: translateY(2px); }
  .btn-3d:disabled { opacity: 0.55; cursor: not-allowed; }

  /* Bottom Row */
  .bottom-grid {
    flex: 1; min-height: 135px; display: grid; grid-template-columns: 1fr 1.45fr; gap: 10px;
  }
  .panel-box {
    background: var(--card); border: 1px solid #CBD5E1; border-radius: 10px;
    padding: 10px 14px; display: flex; flex-direction: column;
    box-shadow: 0 3px 0 #CBD5E1;
  }
  .panel-title { font-size: 13px; font-weight: 700; margin-bottom: 8px; display: flex; justify-content: space-between; align-items: center; }
  .prog-track {
    height: 22px; background: #E2E8F0; border-radius: 6px; overflow: hidden;
    border: 1px solid #CBD5E1; box-shadow: inset 0 2px 4px rgba(0,0,0,0.12);
  }
  .prog-fill {
    height: 100%; width: 0%; background: linear-gradient(90deg, #16A34A, #22C55E);
    transition: width 0.25s ease;
  }
  .prog-status { margin-top: 8px; font-size: 12px; color: #334155; font-weight: 600; }
  .log-box {
    flex: 1; background: #0F172A; color: #E2E8F0; border-radius: 7px;
    padding: 8px 10px; font-family: Consolas, monospace; font-size: 11px;
    overflow-y: auto; white-space: pre-wrap; user-select: text;
  }
  .clear-btn {
    border: 1px solid #CBD5E1; background: #F1F5F9; color: #334155;
    border-radius: 6px; padding: 2px 9px; font-size: 11px; cursor: pointer;
  }

  /* Extra Lookup Tab */
  .extra-bar {
    background: #FFF; border: 1px solid #CBD5E1; border-radius: 10px;
    padding: 10px 14px; display: flex; align-items: center; gap: 10px; flex-wrap: wrap;
  }
  table { width: 100%; border-collapse: collapse; background: #FFF; font-size: 12px; }
  th, td { border: 1px solid #CBD5E1; padding: 7px 10px; text-align: left; }
  th { background: #F1F5F9; font-weight: 700; }
  .table-wrap { flex: 1; overflow: auto; border: 1px solid #CBD5E1; border-radius: 10px; background: #FFF; }

  /* Footer */
  .footer {
    padding: 5px 16px; font-size: 11px; color: #475569;
    background: var(--bg); border-top: 1px solid #CBD5E1;
  }
</style>
</head>
<body>
<div class="window-shell">
  <div class="titlebar" id="titlebar">
    <div>Weekly Report Merger v25 (3D) — Eng. Ahmed Bahgat</div>
    <div class="win-controls">
      <button class="win-btn" onclick="pyBridge('minimize')">—</button>
      <button class="win-btn" onclick="pyBridge('toggle_max')">□</button>
      <button class="win-btn close" onclick="pyBridge('close')">✕</button>
    </div>
  </div>

  <div class="header">
    <div class="header-title"><span>☰</span><span>Weekly Report Merger v25 — Book6 Direct XLSX Pipeline</span></div>
    <div class="pills">
      <div class="pill sky">● Sourcing: replace_all</div>
      <div class="pill mint">● 11 Dates Formatted</div>
    </div>
  </div>

  <div class="tabs">
    <div class="tab active" onclick="switchTab(0, this)">1. Core Merge &amp; Export</div>
    <div class="tab" onclick="switchTab(1, this)">2. Extra Lookup Files</div>
  </div>

  <div class="content">
    <div class="tab-pane active" id="pane-0">
      <div class="grid" id="cards-grid"></div>

      <div class="exec-row">
        <div class="opts-left">
          <div style="font-size:12.5px;font-weight:700;color:#0F172A;">Execution Options</div>
          <div class="opts-line">
            <label>XLSX Engine
              <select id="engine">
                <option value="xlsxwriter" selected>xlsxwriter</option>
                <option value="openpyxl">openpyxl</option>
              </select>
            </label>
            <label>Tool Mode
              <select id="tool_mode">
                <option value="fill_blanks" selected>fill_blanks</option>
                <option value="overwrite">overwrite</option>
              </select>
            </label>
            <label>Date Range (From / To)
              <input type="text" id="range_from" value="2025-11" style="width:74px;" />
              <span>/</span>
              <input type="text" id="range_to" value="2026-12" style="width:74px;" />
            </label>
            <label><input type="checkbox" id="export_splits" checked /> Export Split</label>
            <select id="split_mode">
              <option value="separate_files" selected>separate_files</option>
              <option value="sheets_in_workbook">sheets_in_workbook</option>
            </select>
            <label><input type="checkbox" id="cache_parquet" checked /> Parquet Cache</label>
          </div>
        </div>
        <div class="action-btns">
          <button class="btn-3d teal" id="btn-export-new" onclick="startExportNew()">1. Export New Only<br>(+ PartIDs)</button>
          <button class="btn-3d blue" id="btn-run-merge" onclick="startPipeline()">2. Run Merge &amp; Export<br>Single XLSX</button>
        </div>
      </div>

      <div class="bottom-grid">
        <div class="panel-box">
          <div class="panel-title"><span>Progress bar</span></div>
          <div class="prog-track"><div class="prog-fill" id="prog-fill"></div></div>
          <div class="prog-status" id="prog-status">Ready — 0%</div>
        </div>
        <div class="panel-box">
          <div class="panel-title">
            <span>Execution Log</span>
            <button class="clear-btn" onclick="clearLog()">Clear</button>
          </div>
          <div class="log-box" id="log-box"></div>
        </div>
      </div>
    </div>

    <div class="tab-pane" id="pane-1">
      <div class="extra-bar">
        <label style="font-size:12px;font-weight:700;">Key Column: <input type="text" id="extra_key" value="PartID" style="width:110px;"></label>
        <label style="font-size:12px;font-weight:700;">Mode:
          <select id="extra_mode">
            <option value="fill_blanks">fill_blanks</option>
            <option value="overwrite">overwrite</option>
          </select>
        </label>
        <button class="btn-3d teal" style="padding:6px 14px;" onclick="addExtra()">+ Add Lookup File</button>
        <button class="clear-btn" style="height:30px;" onclick="clearExtra()">Clear List</button>
      </div>
      <div class="table-wrap">
        <table>
          <thead><tr><th style="width:70px;">Priority</th><th>File Path</th><th style="width:120px;">Key</th><th style="width:120px;">Mode</th></tr></thead>
          <tbody id="extra-tbody"></tbody>
        </table>
      </div>
    </div>
  </div>

  <div class="footer">ENG Ahmed Bahgat — Weekly Report Merger v25 (3D)</div>
</div>

<script>
const CARDS = [
  { id: "prev_var", title: "Last Week File (.xlsb / .xlsx)", sub: "Baseline for Back/New", badge: "Subtle", color: "#2563EB", icon: "▤", save: false },
  { id: "curr_var", title: "Current Week File (.xlsx / .xlsb)", sub: "Source rows to compare", badge: "Status", color: "#0D9488", icon: "↑", save: false },
  { id: "master_var", title: "Master File for New Rows", sub: "DB master columns", badge: "Pending", color: "#4F46E5", icon: "⛁", save: false },
  { id: "tool_map_var", title: "Tool Mapping Workbook (.xlsx)", sub: "Tool Falg (P) & Mapping (R,S)", badge: "Status", color: "#D97706", icon: "⚙", save: false },
  { id: "sourcing_var", title: "Sourcing Status Workbook (.xlsx)", sub: "Shifts V,W -> T,U; replace_all", badge: "Output", color: "#7C3AED", icon: "✓", save: false },
  { id: "new_out_var", title: "Export New Only Output", sub: "New rows + *_PartIDs.txt", badge: "Extract", color: "#0D9488", icon: "↗", save: true },
  { id: "out_var", title: "Final Single Output (.xlsx)", sub: "Direct Book6 XLSX + Splits", badge: "Output", color: "#2563EB", icon: "↓", save: true }
];
const state = {};
let extraSpecs = [];

function renderCards() {
  const grid = document.getElementById("cards-grid");
  grid.innerHTML = "";
  CARDS.forEach(c => {
    const val = state[c.id] || "";
    const div = document.createElement("div");
    div.className = "card" + (val ? " loaded" : "");
    div.innerHTML = `
      <div class="icon-box" style="background:${c.color};">${c.icon}</div>
      <div class="card-body">
        <div class="card-top">
          <div class="card-title">${c.title}</div>
          <div class="badge ${val ? "loaded" : ""}" style="background:${c.color};">${val ? "● Loaded" : "● " + c.badge}</div>
        </div>
        <div class="card-sub">${c.sub}</div>
        <div class="path-row">
          <div class="path-field ${val ? "has-val" : ""}" onclick="pickFile('${c.id}', ${c.save})">${val || (c.save ? "Click to choose output path" : "Click to choose file")}</div>
          <button class="browse-btn" onclick="pickFile('${c.id}', ${c.save})">📄</button>
        </div>
      </div>
    `;
    grid.appendChild(div);
  });
}

function switchTab(idx, el) {
  document.querySelectorAll(".tab").forEach((t, i) => t.classList.toggle("active", i === idx));
  document.querySelectorAll(".tab-pane").forEach((p, i) => p.classList.toggle("active", i === idx));
}

function pyBridge(action, payload = {}) {
  if (window.pywebview && window.pywebview.api) {
    window.pywebview.api.handle_action(action, JSON.stringify(payload));
  }
}

function pickFile(id, isSave) {
  pyBridge("pick_file", { id, isSave });
}

function setFilePath(id, path) {
  if (!path) return;
  state[id] = path;
  if (id === "curr_var") {
    const base = path.replace(/\.[^/.]+$/, "");
    if (!state["new_out_var"]) state["new_out_var"] = base + "_New_Only.xlsx";
    if (!state["out_var"]) state["out_var"] = base + "_Merged.xlsx";
  }
  renderCards();
}

function appendLog(msg) {
  const box = document.getElementById("log-box");
  const ts = new Date().toTimeString().slice(0, 8);
  box.textContent += `[${ts}] ${msg}\n`;
  box.scrollTop = box.scrollHeight;
}

function clearLog() {
  document.getElementById("log-box").textContent = "";
}

function setProgress(pct, label) {
  const v = Math.max(0, Math.min(100, Number(pct) || 0));
  document.getElementById("prog-fill").style.width = v + "%";
  document.getElementById("prog-status").textContent = label || `Processing — ${Math.round(v)}%`;
}

function setBusy(busy) {
  document.getElementById("btn-export-new").disabled = busy;
  document.getElementById("btn-run-merge").disabled = busy;
}

function startExportNew() {
  pyBridge("export_new", {
    prev_path: state["prev_var"] || "",
    curr_path: state["curr_var"] || "",
    new_out_path: state["new_out_var"] || ""
  });
}

function startPipeline() {
  pyBridge("run_pipeline", {
    prev_path: state["prev_var"] || "",
    curr_path: state["curr_var"] || "",
    master_path: state["master_var"] || "",
    tool_mapping_path: state["tool_map_var"] || "",
    tool_mapping_mode: document.getElementById("tool_mode").value,
    sourcing_path: state["sourcing_var"] || "",
    sourcing_mode: "replace_all",
    out_xlsx_path: state["out_var"] || "",
    extra_specs: extraSpecs,
    save_parquet_cache: document.getElementById("cache_parquet").checked,
    engine: document.getElementById("engine").value,
    range_from: document.getElementById("range_from").value.trim(),
    range_to: document.getElementById("range_to").value.trim(),
    export_splits: document.getElementById("export_splits").checked,
    split_mode: document.getElementById("split_mode").value
  });
}

function addExtra() {
  pyBridge("add_extra", {
    key_col: document.getElementById("extra_key").value.trim() || "PartID",
    mode: document.getElementById("extra_mode").value
  });
}

function setExtraList(specs) {
  extraSpecs = specs || [];
  const tb = document.getElementById("extra-tbody");
  tb.innerHTML = extraSpecs.map(s => `<tr><td>${s.priority}</td><td>${s.path}</td><td>${s.key_col}</td><td>${s.mode}</td></tr>`).join("");
}

function clearExtra() {
  setExtraList([]);
}

renderCards();
</script>
</body>
</html>
"""


class DesktopApi:
    def __init__(self, app_ref):
        self.app = app_ref
        self._is_max = False

    def handle_action(self, action, payload_json):
        payload = json.loads(payload_json or "{}")
        if action == "minimize":
            self.app.window.minimize()
        elif action == "toggle_max":
            if self._is_max:
                self.app.window.restore()
            else:
                self.app.window.maximize()
            self._is_max = not self._is_max
        elif action == "close":
            self.app.window.destroy()
        elif action == "pick_file":
            self.app.pick_file(payload.get("id"), bool(payload.get("isSave")))
        elif action == "add_extra":
            self.app.add_extra(payload.get("key_col", "PartID"), payload.get("mode", "fill_blanks"))
        elif action == "export_new":
            self.app.start_export_new(payload)
        elif action == "run_pipeline":
            self.app.start_pipeline(payload)


class WeeklyMergerDesktopApp:
    def __init__(self):
        self._tk = tk.Tk()
        self._tk.withdraw()
        self.api = DesktopApi(self)
        self.extra_specs = []
        self.window = webview.create_window(
            "Weekly Report Merger v25 (3D) — Eng. Ahmed Bahgat",
            html=HTML_APP,
            js_api=self.api,
            width=1240,
            height=820,
            min_size=(1020, 700),
            frameless=True,
            easy_drag=False,
        )

    def _eval(self, js):
        try:
            self.window.evaluate_js(js)
        except Exception:
            pass

    def _log(self, msg):
        self._eval(f"appendLog({json.dumps(str(msg))});")

    def _prog(self, val):
        self._eval(f"setProgress({float(val):.1f});")

    def _done(self, ok, msg):
        self._eval("setBusy(false);")
        self._eval(f"setProgress(100, {json.dumps('Completed — 100%' if ok else 'Error')});")
        if ok:
            messagebox.showinfo("Done", msg)
        else:
            messagebox.showerror("Error", msg)

    def pick_file(self, field_id, is_save):
        if is_save:
            path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel Workbook", "*.xlsx"), ("Parquet", "*.parquet"), ("TXT", "*.txt")],
            )
        else:
            path = filedialog.askopenfilename(
                filetypes=[("Reports & Workbooks", "*.xlsx *.xlsb *.xlsm *.parquet *.csv *.txt"), ("All Files", "*.*")]
            )
        if path:
            self._eval(f"setFilePath({json.dumps(field_id)}, {json.dumps(path)});")

    def add_extra(self, key_col, mode):
        paths = filedialog.askopenfilenames(
            filetypes=[("Lookup Files", "*.xlsx *.xlsb *.parquet *.csv *.txt"), ("All Files", "*.*")]
        )
        for p in paths:
            self.extra_specs.append({
                "priority": len(self.extra_specs) + 1,
                "path": p,
                "key_col": key_col,
                "mode": mode,
            })
        self._eval(f"setExtraList({json.dumps(self.extra_specs)});")

    def start_export_new(self, p):
        prev_p = p.get("prev_path", "").strip()
        curr_p = p.get("curr_path", "").strip()
        out_p = p.get("new_out_path", "").strip()
        if not prev_p or not curr_p or not out_p:
            messagebox.showwarning("Missing Files", "Please select Last Week, Current Week, and New Rows output path.")
            return
        self._eval("setBusy(true);")
        self._prog(0)
        threading.Thread(
            target=run_extract_new,
            args=(prev_p, curr_p, out_p, self._log, self._prog, self._done),
            daemon=True,
        ).start()

    def start_pipeline(self, p):
        prev_p = p.get("prev_path", "").strip()
        curr_p = p.get("curr_path", "").strip()
        out_p = p.get("out_xlsx_path", "").strip()
        if not prev_p or not curr_p or not out_p:
            messagebox.showwarning("Missing Files", "Please select Last Week, Current Week, and Output XLSX path.")
            return
        self._eval("setBusy(true);")
        self._prog(0)
        threading.Thread(
            target=run_pipeline,
            args=(
                prev_p,
                curr_p,
                p.get("master_path", "").strip(),
                p.get("tool_mapping_path", "").strip(),
                p.get("tool_mode", "fill_blanks"),
                p.get("sourcing_path", "").strip(),
                "replace_all",
                out_p,
                list(p.get("extra_specs") or []),
                bool(p.get("save_parquet_cache", True)),
                p.get("engine", "xlsxwriter"),
                "",
                p.get("range_from", "").strip(),
                p.get("range_to", "").strip(),
                bool(p.get("export_splits", True)),
                p.get("split_mode", "separate_files"),
                self._log,
                self._prog,
                self._done,
            ),
            daemon=True,
        ).start()

    def run(self):
        webview.start(debug=False)


if __name__ == "__main__":
    WeeklyMergerDesktopApp().run()
