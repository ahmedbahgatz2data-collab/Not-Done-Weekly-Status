import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import openpyxl
from python_calamine import CalamineWorkbook

BOOK6_TEMPLATE_HEADERS = ['Zpart', 'ZSupplier', 'Z Company Latest', 'Product Line', 'DataSheet', 'PartID', 'Lifecycle', 'Pri', '&& ', 'Flag', 'rep', 'XX', 'XX', 'LW-Status', 'Status', 'Tool', 'Side', 'Mapping', 'Module Name', 'Final Status', 'Final Comment', 'Final Status', 'Comment', 'URLs', 'PartID', 'ZPartNumber', 'ZCompanyName', 'LatestCompany', 'CompanyLC', 'ZLC', 'LastTimeBuyDate', 'LastShipDate', 'EndOfSupportDate', 'Obsolescence date', 'LC-change-Date', 'SourceType', 'ZURLSource', 'OnlineSource', 'OnlineSource', 'RevisionID', 'ProccessingDate', 'LastCheckDate', 'Comment', 'Reason', 'FamilyBasePart', 'OtherSource', 'OfflineSource', 'OtherRevisionID', 'WebExtractorPart', 'SourceName', 'Distributer', 'SourceTypeDetail', 'MaskID', 'LCCode', 'LCCodeNew', 'LastKnown-date', 'Cs Status', 'LcCustomer', 'CSCount', 'WorkedBy', 'HistoryStatus', 'Family-ZLC', 'Mask LC', 'CreatedBy', 'CreatedDate', 'ModifiedBy', 'ModifiedDate', 'FamilyName', 'OnlineURL', 'LocalURL', 'ProductName', 'Part Mask', 'PartCategory', 'PartStatus', 'PartCreatedDate', 'Common Signature', 'Part Signature', 'DatasheetOnline', 'DatasheetLocal', 'Status']

TARGET_LEN = len(BOOK6_TEMPLATE_HEADERS)  # 80 columns (A..CB)
MASTER_START_IDX = 24  # Column Y (PartID)
FLAG_IDX = 9           # Column J (Flag)


def norm_key(val):
    if val is None:
        return ""
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s


def read_sheet_rows(path, progress_cb=None, label=""):
    ext = os.path.splitext(path)[1].lower()
    if ext in (".txt", ".csv"):
        sep = "\t" if ext == ".txt" else ","
        rows = []
        with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
            for i, line in enumerate(f):
                rows.append(line.rstrip("\r\n").split(sep))
                if progress_cb and i % 25000 == 0:
                    progress_cb(f"{label}: Read {i:,} rows...")
        return rows

    if ext == ".xlsb":
        wb = CalamineWorkbook.from_path(path)
        sheet_name = wb.sheet_names[0]
        raw = wb.get_sheet_by_name(sheet_name).to_python()
        if progress_cb:
            progress_cb(f"{label}: Loaded {len(raw):,} rows from '{sheet_name}'.")
        return [list(r) for r in raw]

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = []
    for i, r in enumerate(ws.iter_rows(values_only=True)):
        rows.append(list(r))
        if progress_cb and i % 25000 == 0:
            progress_cb(f"{label}: Read {i:,} rows...")
    wb.close()
    return rows


def duplicate_column_adjacent(header, rows, col_name="OnlineSource"):
    """
    Duplicates OnlineSource right next to itself in the Master file
    with the exact same header name and cell values (no rows dropped).
    """
    if col_name not in header:
        return header, rows
    idx = header.index(col_name)
    new_header = list(header)
    new_header.insert(idx + 1, header[idx])

    new_rows = []
    for r in rows:
        row_copy = list(r)
        if len(row_copy) <= idx:
            row_copy.extend([""] * (idx + 1 - len(row_copy)))
        row_copy.insert(idx + 1, row_copy[idx])
        new_rows.append(row_copy)
    return new_header, new_rows


def clean_val(v):
    return "" if v is None else v


def build_new_row(curr_row, master_row_dup):
    out = [""] * TARGET_LEN
    limit_curr = min(len(curr_row), MASTER_START_IDX)
    for i in range(limit_curr):
        out[i] = clean_val(curr_row[i])
    out[FLAG_IDX] = "New"
    if master_row_dup is not None:
        max_copy = min(len(master_row_dup), TARGET_LEN - MASTER_START_IDX)
        for j in range(max_copy):
            out[MASTER_START_IDX + j] = clean_val(master_row_dup[j])
    return out


def build_back_row(prev_row):
    out = [""] * TARGET_LEN
    max_copy = min(len(prev_row), TARGET_LEN)
    for i in range(max_copy):
        out[i] = clean_val(prev_row[i])
    out[FLAG_IDX] = "Back"
    return out


def load_prev_map(prev_path, log_cb):
    log_cb("Reading Last Week file...")
    prev_rows = read_sheet_rows(prev_path, log_cb, "Last Week")
    if not prev_rows:
        raise ValueError("Last Week file is empty.")
    prev_header = [str(h).strip() if h is not None else "" for h in prev_rows[0]]
    if "PartID" not in prev_header:
        raise ValueError("Column 'PartID' not found in Last Week file.")
    prev_pid_idx = prev_header.index("PartID")

    prev_map = {}
    for r in prev_rows[1:]:
        if not r:
            continue
        pid = norm_key(r[prev_pid_idx] if prev_pid_idx < len(r) else "")
        if pid and pid not in prev_map:
            prev_map[pid] = r
    del prev_rows
    log_cb(f"Indexed {len(prev_map):,} unique PartIDs from Last Week.")
    return prev_map


def load_curr_rows(curr_path, log_cb):
    log_cb("Reading Current Week file...")
    curr_rows = read_sheet_rows(curr_path, log_cb, "Current Week")
    if not curr_rows:
        raise ValueError("Current Week file is empty.")
    curr_header = [str(h).strip() if h is not None else "" for h in curr_rows[0]]
    if "PartID" not in curr_header:
        raise ValueError("Column 'PartID' not found in Current Week file.")
    curr_pid_idx = curr_header.index("PartID")
    return curr_header, curr_pid_idx, curr_rows[1:]


def run_extract_new(prev_path, curr_path, new_out_path, log_cb, prog_cb, done_cb):
    """
    Stage 1: Compare Last Week vs Current Week and export New rows
    (plus a companion *_PartIDs.txt list for easy DB pulling).
    """
    try:
        prev_map = load_prev_map(prev_path, log_cb)
        curr_header, curr_pid_idx, curr_data = load_curr_rows(curr_path, log_cb)

        new_rows = []
        new_pids = []
        seen_new_pids = set()
        back_count = 0
        dup_curr_count = 0
        seen_curr_pids = set()
        total = max(len(curr_data), 1)

        for idx, r in enumerate(curr_data, start=1):
            if not r:
                continue
            pid = norm_key(r[curr_pid_idx] if curr_pid_idx < len(r) else "")
            if pid:
                if pid in seen_curr_pids:
                    dup_curr_count += 1
                else:
                    seen_curr_pids.add(pid)

            if pid and pid in prev_map:
                back_count += 1
            else:
                new_rows.append(r)
                if pid and pid not in seen_new_pids:
                    seen_new_pids.add(pid)
                    new_pids.append(pid)

            if idx % 10000 == 0:
                prog_cb((idx / total) * 80)
                log_cb(f"Compared {idx:,} / {total:,} rows...")

        out_ext = os.path.splitext(new_out_path)[1].lower()
        if out_ext == ".txt":
            with open(new_out_path, "w", encoding="utf-8-sig", newline="") as f:
                f.write("\t".join("" if v is None else str(v) for v in curr_header) + "\n")
                for r in new_rows:
                    f.write("\t".join("" if v is None else str(v) for v in r) + "\n")
        else:
            wb_out = openpyxl.Workbook(write_only=True)
            ws_out = wb_out.create_sheet(title="New_Rows")
            ws_out.append(curr_header)
            for r in new_rows:
                ws_out.append([clean_val(v) for v in r])
            wb_out.save(new_out_path)
            wb_out.close()

        ids_path = os.path.splitext(new_out_path)[0] + "_PartIDs.txt"
        with open(ids_path, "w", encoding="utf-8") as f:
            f.write("\n".join(new_pids))

        prog_cb(100)
        summary = (
            f"Stage 1 Complete!\n"
            f"Total Current: {len(curr_data):,} | Back: {back_count:,} | "
            f"New Rows: {len(new_rows):,} | Unique New PartIDs: {len(new_pids):,}\n"
            f"Duplicate PartIDs in Current: {dup_curr_count:,}\n"
            f"Saved IDs list: {ids_path}"
        )
        log_cb(summary.replace("\n", " | "))
        done_cb(True, summary)
    except Exception as e:
        log_cb(f"ERROR: {e}")
        done_cb(False, str(e))


def run_merge(prev_path, curr_path, master_path, out_path, log_cb, prog_cb, done_cb):
    """
    Stage 2: Full merge using Last Week (Back), Master after duplicating
    OnlineSource adjacent (New starting at Col Y), and Book6 header.
    """
    try:
        prev_map = load_prev_map(prev_path, log_cb)

        master_map = {}
        missing_master_pids = []
        if master_path:
            log_cb("Reading Master file (LCMasterInput)...")
            master_rows = read_sheet_rows(master_path, log_cb, "Master")
            if not master_rows:
                raise ValueError("Master file is empty.")
            master_header = [str(h).strip() if h is not None else "" for h in master_rows[0]]
            if "PartID" not in master_header:
                raise ValueError("Column 'PartID' not found in Master file.")

            m_data_rows = master_rows[1:]
            master_header, m_data_rows = duplicate_column_adjacent(
                master_header, m_data_rows, "OnlineSource"
            )
            m_pid_idx = master_header.index("PartID")

            for r in m_data_rows:
                if not r:
                    continue
                pid = norm_key(r[m_pid_idx] if m_pid_idx < len(r) else "")
                if pid and pid not in master_map:
                    master_map[pid] = r

            del master_rows, m_data_rows
            log_cb(
                f"Indexed {len(master_map):,} unique PartIDs from Master "
                f"({len(master_header)} cols after duplicating OnlineSource adjacent)."
            )

        curr_header, curr_pid_idx, curr_data = load_curr_rows(curr_path, log_cb)

        out_header = list(BOOK6_TEMPLATE_HEADERS)
        matched_count = 0
        new_count = 0
        master_matched = 0
        seen_missing = set()
        total = max(len(curr_data), 1)

        def process_row(r):
            nonlocal matched_count, new_count, master_matched
            pid = norm_key(r[curr_pid_idx] if curr_pid_idx < len(r) else "")

            if pid and pid in prev_map:
                matched_count += 1
                return build_back_row(prev_map[pid])

            new_count += 1
            m_row = master_map.get(pid) if (master_path and pid) else None
            if m_row is not None:
                master_matched += 1
            elif master_path and pid and pid not in seen_missing:
                seen_missing.add(pid)
                missing_master_pids.append(pid)
            return build_new_row(r, m_row)

        out_ext = os.path.splitext(out_path)[1].lower()
        if out_ext == ".txt":
            with open(out_path, "w", encoding="utf-8-sig", newline="") as f:
                f.write("\t".join("" if v is None else str(v) for v in out_header) + "\n")
                for idx, r in enumerate(curr_data, start=1):
                    row_out = process_row(r)
                    f.write("\t".join("" if v is None else str(v) for v in row_out) + "\n")
                    if idx % 10000 == 0:
                        prog_cb((idx / total) * 100)
                        log_cb(f"Processed {idx:,} / {total:,} rows...")
        else:
            wb_out = openpyxl.Workbook(write_only=True)
            ws_out = wb_out.create_sheet(title="Sheet1")
            ws_out.append(out_header)

            for idx, r in enumerate(curr_data, start=1):
                ws_out.append(process_row(r))
                if idx % 10000 == 0:
                    prog_cb((idx / total) * 100)
                    log_cb(f"Processed {idx:,} / {total:,} rows...")

            wb_out.save(out_path)
            wb_out.close()

        missing_note = ""
        if missing_master_pids:
            miss_path = os.path.splitext(out_path)[0] + "_Missing_In_Master.txt"
            with open(miss_path, "w", encoding="utf-8") as f:
                f.write("\n".join(missing_master_pids))
            missing_note = f" | Missing in Master: {len(missing_master_pids):,} (saved: {miss_path})"

        prog_cb(100)
        summary = (
            f"Merge Completed Successfully!\n"
            f"Total Rows: {matched_count + new_count:,} | "
            f"Back: {matched_count:,} | "
            f"New: {new_count:,} (Matched in Master: {master_matched:,}){missing_note}"
        )
        log_cb(summary.replace("\n", " | "))
        done_cb(True, summary)
    except Exception as e:
        log_cb(f"ERROR: {e}")
        done_cb(False, str(e))


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Weekly Report Merger — Eng. Ahmed Bahgat")
        self.geometry("780x590")
        self.configure(bg="#F8FAFC")

        self.prev_var = tk.StringVar()
        self.curr_var = tk.StringVar()
        self.new_out_var = tk.StringVar()
        self.master_var = tk.StringVar()
        self.out_var = tk.StringVar()

        pad = {"padx": 14, "pady": 5}
        tk.Label(
            self,
            text="Weekly Report Merger (Stage 1: Export New | Stage 2: Full Book6 Merge)",
            font=("Segoe UI", 12, "bold"),
            bg="#F8FAFC",
            fg="#0F172A",
        ).pack(pady=(12, 6))

        self._file_row("Last Week File (.xlsb / .xlsx / .txt):", self.prev_var, self._pick_prev).pack(fill="x", **pad)
        self._file_row("Current Week File (.xlsx / .xlsb / .txt):", self.curr_var, self._pick_curr).pack(fill="x", **pad)
        self._file_row("Stage 1 — New Rows Output (.xlsx or .txt):", self.new_out_var, self._pick_new_out, save=True).pack(fill="x", **pad)
        self._file_row("Stage 2 — Master File for New Rows (.xlsx / .xlsb / .txt):", self.master_var, self._pick_master).pack(fill="x", **pad)
        self._file_row("Stage 2 — Final Merged Output (.xlsx or .txt):", self.out_var, self._pick_out, save=True).pack(fill="x", **pad)

        btn_row = tk.Frame(self, bg="#F8FAFC")
        btn_row.pack(pady=10)

        self.extract_btn = tk.Button(
            btn_row,
            text="1. Export New Only",
            font=("Segoe UI", 10, "bold"),
            bg="#0F766E",
            fg="white",
            relief="flat",
            padx=18,
            pady=8,
            command=self._start_extract_new,
        )
        self.extract_btn.pack(side="left", padx=6)

        self.run_btn = tk.Button(
            btn_row,
            text="2. Run Full Merge",
            font=("Segoe UI", 10, "bold"),
            bg="#2563EB",
            fg="white",
            relief="flat",
            padx=18,
            pady=8,
            command=self._start_merge,
        )
        self.run_btn.pack(side="left", padx=6)

        self.prog = ttk.Progressbar(self, mode="determinate", maximum=100)
        self.prog.pack(fill="x", padx=16, pady=(0, 8))

        self.log = tk.Text(self, height=10, bg="white", fg="#1E293B", font=("Consolas", 9), state="disabled")
        self.log.pack(fill="both", expand=True, padx=16, pady=(0, 14))

    def _file_row(self, label, var, cmd, save=False):
        frame = tk.Frame(self, bg="#F8FAFC")
        tk.Label(frame, text=label, bg="#F8FAFC", fg="#334155", anchor="w").pack(fill="x")
        row = tk.Frame(frame, bg="#F8FAFC")
        row.pack(fill="x")
        tk.Entry(row, textvariable=var, bg="white", relief="solid", bd=1).pack(side="left", fill="x", expand=True, ipady=4)
        tk.Button(row, text="Save As" if save else "Browse", command=cmd, bg="#E2E8F0", relief="flat", padx=12).pack(side="left", padx=(6, 0))
        return frame

    def _pick_prev(self):
        p = filedialog.askopenfilename(filetypes=[("Reports", "*.xlsb *.xlsx *.csv *.txt"), ("All Files", "*.*")])
        if p:
            self.prev_var.set(p)

    def _pick_curr(self):
        p = filedialog.askopenfilename(filetypes=[("Reports", "*.xlsx *.xlsb *.csv *.txt"), ("All Files", "*.*")])
        if p:
            self.curr_var.set(p)
            base = os.path.splitext(p)[0]
            if not self.new_out_var.get():
                self.new_out_var.set(f"{base}_New_Only.xlsx")
            if not self.out_var.get():
                self.out_var.set(f"{base}_Merged.xlsx")

    def _pick_new_out(self):
        p = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Workbook", "*.xlsx"), ("Tab-Delimited TXT", "*.txt")])
        if p:
            self.new_out_var.set(p)

    def _pick_master(self):
        p = filedialog.askopenfilename(filetypes=[("Master Excel/Text", "*.xlsx *.xlsb *.csv *.txt"), ("All Files", "*.*")])
        if p:
            self.master_var.set(p)

    def _pick_out(self):
        p = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Workbook", "*.xlsx"), ("Tab-Delimited TXT", "*.txt")])
        if p:
            self.out_var.set(p)

    def _append_log(self, msg):
        def _ui():
            self.log.configure(state="normal")
            self.log.insert("end", msg + "\n")
            self.log.see("end")
            self.log.configure(state="disabled")
        self.after(0, _ui)

    def _set_prog(self, val):
        self.after(0, lambda: self.prog.configure(value=val))

    def _set_buttons(self, enabled):
        state = "normal" if enabled else "disabled"
        self.extract_btn.configure(state=state)
        self.run_btn.configure(state=state)

    def _done(self, ok, msg):
        def _ui():
            self._set_buttons(True)
            if ok:
                messagebox.showinfo("Done", msg)
            else:
                messagebox.showerror("Error", msg)
        self.after(0, _ui)

    def _start_extract_new(self):
        prev_p = self.prev_var.get().strip()
        curr_p = self.curr_var.get().strip()
        new_out_p = self.new_out_var.get().strip()
        if not prev_p or not curr_p or not new_out_p:
            messagebox.showwarning("Missing Files", "Please select Last Week file, Current Week file, and New Rows output path.")
            return
        self._set_buttons(False)
        self.prog.configure(value=0)
        threading.Thread(
            target=run_extract_new,
            args=(prev_p, curr_p, new_out_p, self._append_log, self._set_prog, self._done),
            daemon=True,
        ).start()

    def _start_merge(self):
        prev_p = self.prev_var.get().strip()
        curr_p = self.curr_var.get().strip()
        master_p = self.master_var.get().strip()
        out_p = self.out_var.get().strip()
        if not prev_p or not curr_p or not out_p:
            messagebox.showwarning("Missing Files", "Please select Last Week file, Current Week file, and Output path.")
            return
        self._set_buttons(False)
        self.prog.configure(value=0)
        threading.Thread(
            target=run_merge,
            args=(prev_p, curr_p, master_p, out_p, self._append_log, self._set_prog, self._done),
            daemon=True,
        ).start()


if __name__ == "__main__":
    App().mainloop()
