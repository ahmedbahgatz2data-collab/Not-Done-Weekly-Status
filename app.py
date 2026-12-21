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
    """
    For New rows:
    1. Keep columns before Y (0..23) straight from the Current Week row (in order).
    2. Put 'New' in Column J (index 9, Flag).
    3. Place the ENTIRE Master row (after duplicating OnlineSource adjacent)
       verbatim starting at Column Y (index 24, PartID) — no name guessing.
    """
    out = [""] * TARGET_LEN

    # 1. Copy Current Week columns straight into positions before Y (A..X)
    limit_curr = min(len(curr_row), MASTER_START_IDX)
    for i in range(limit_curr):
        out[i] = clean_val(curr_row[i])

    # 2. Set Flag = "New" in Column J
    out[FLAG_IDX] = "New"

    # 3. Paste Master row (with adjacent duplicated OnlineSource) verbatim starting at Y (index 24)
    if master_row_dup is not None:
        max_copy = min(len(master_row_dup), TARGET_LEN - MASTER_START_IDX)
        for j in range(max_copy):
            out[MASTER_START_IDX + j] = clean_val(master_row_dup[j])

    return out


def build_back_row(prev_row):
    """
    For Back rows:
    Copy the ENTIRE Last Week row verbatim in order (up to 80 columns),
    and set Column J (index 9, Flag) = "Back".
    """
    out = [""] * TARGET_LEN
    max_copy = min(len(prev_row), TARGET_LEN)
    for i in range(max_copy):
        out[i] = clean_val(prev_row[i])
    out[FLAG_IDX] = "Back"
    return out


def run_merge(prev_path, curr_path, master_path, out_path, log_cb, prog_cb, done_cb):
    try:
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

        master_map = {}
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

        log_cb("Reading Current Week file...")
        curr_rows = read_sheet_rows(curr_path, log_cb, "Current Week")
        if not curr_rows:
            raise ValueError("Current Week file is empty.")

        curr_header = [str(h).strip() if h is not None else "" for h in curr_rows[0]]
        if "PartID" not in curr_header:
            raise ValueError("Column 'PartID' not found in Current Week file.")
        curr_pid_idx = curr_header.index("PartID")

        out_header = list(BOOK6_TEMPLATE_HEADERS)
        matched_count = 0
        new_count = 0
        master_matched = 0
        total = max(len(curr_rows) - 1, 1)

        def process_row(r):
            nonlocal matched_count, new_count, master_matched
            pid = norm_key(r[curr_pid_idx] if curr_pid_idx < len(r) else "")

            # Back: exact copy of Last Week row with Flag = "Back" in J
            if pid and pid in prev_map:
                matched_count += 1
                return build_back_row(prev_map[pid])

            # New: keep Current Week cols (A..X), Flag = "New" in J,
            # paste Master row verbatim starting at Y (index 24)
            new_count += 1
            m_row = master_map.get(pid) if (master_path and pid) else None
            if m_row is not None:
                master_matched += 1
            return build_new_row(r, m_row)

        out_ext = os.path.splitext(out_path)[1].lower()
        if out_ext == ".txt":
            with open(out_path, "w", encoding="utf-8-sig", newline="") as f:
                f.write("\t".join("" if v is None else str(v) for v in out_header) + "\n")
                for idx, r in enumerate(curr_rows[1:], start=1):
                    row_out = process_row(r)
                    f.write("\t".join("" if v is None else str(v) for v in row_out) + "\n")
                    if idx % 10000 == 0:
                        prog_cb((idx / total) * 100)
                        log_cb(f"Processed {idx:,} / {total:,} rows...")
        else:
            wb_out = openpyxl.Workbook(write_only=True)
            ws_out = wb_out.create_sheet(title="Sheet1")
            ws_out.append(out_header)

            for idx, r in enumerate(curr_rows[1:], start=1):
                ws_out.append(process_row(r))
                if idx % 10000 == 0:
                    prog_cb((idx / total) * 100)
                    log_cb(f"Processed {idx:,} / {total:,} rows...")

            wb_out.save(out_path)
            wb_out.close()

        prog_cb(100)
        summary = (
            f"Merge Completed Successfully!\n"
            f"Total Rows: {matched_count + new_count:,} | "
            f"Back: {matched_count:,} | "
            f"New: {new_count:,} (Matched in Master: {master_matched:,})"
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
        self.geometry("760x540")
        self.configure(bg="#F8FAFC")

        self.prev_var = tk.StringVar()
        self.curr_var = tk.StringVar()
        self.master_var = tk.StringVar()
        self.out_var = tk.StringVar()

        pad = {"padx": 14, "pady": 6}
        tk.Label(
            self,
            text="Weekly Report Merger (Book6 Header | Back: Last Week | New: Master from Col Y)",
            font=("Segoe UI", 12, "bold"),
            bg="#F8FAFC",
            fg="#0F172A",
        ).pack(pady=(14, 8))

        self._file_row("Last Week File (.xlsb / .xlsx / .txt):", self.prev_var, self._pick_prev).pack(fill="x", **pad)
        self._file_row("Current Week File (.xlsx / .xlsb / .txt):", self.curr_var, self._pick_curr).pack(fill="x", **pad)
        self._file_row("Master File for New Rows (.xlsx / .xlsb / .txt):", self.master_var, self._pick_master).pack(fill="x", **pad)
        self._file_row("Output File (.xlsx or .txt):", self.out_var, self._pick_out, save=True).pack(fill="x", **pad)

        self.run_btn = tk.Button(
            self,
            text="Run Merge",
            font=("Segoe UI", 11, "bold"),
            bg="#2563EB",
            fg="white",
            relief="flat",
            padx=24,
            pady=8,
            command=self._start,
        )
        self.run_btn.pack(pady=10)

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
            if not self.out_var.get():
                base = os.path.splitext(p)[0]
                self.out_var.set(f"{base}_Merged.xlsx")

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

    def _done(self, ok, msg):
        def _ui():
            self.run_btn.configure(state="normal")
            if ok:
                messagebox.showinfo("Done", msg)
            else:
                messagebox.showerror("Error", msg)
        self.after(0, _ui)

    def _start(self):
        prev_p = self.prev_var.get().strip()
        curr_p = self.curr_var.get().strip()
        master_p = self.master_var.get().strip()
        out_p = self.out_var.get().strip()
        if not prev_p or not curr_p or not out_p:
            messagebox.showwarning("Missing Files", "Please select Last Week file, Current Week file, and Output path.")
            return
        self.run_btn.configure(state="disabled")
        self.prog.configure(value=0)
        threading.Thread(
            target=run_merge,
            args=(prev_p, curr_p, master_p, out_p, self._append_log, self._set_prog, self._done),
            daemon=True,
        ).start()


if __name__ == "__main__":
    App().mainloop()
