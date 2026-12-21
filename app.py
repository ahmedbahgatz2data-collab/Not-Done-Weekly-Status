import os
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import openpyxl
from python_calamine import CalamineWorkbook

BOOK6_TEMPLATE_HEADERS = ['Zpart', 'ZSupplier', 'Z Company Latest', 'Product Line', 'DataSheet', 'PartID', 'Lifecycle', 'Pri', '&& ', 'Flag', 'rep', 'XX', 'XX', 'LW-Status', 'Status', 'Tool', 'Side', 'Mapping', 'Module Name', 'Final Status', 'Final Comment', 'Final Status', 'Comment', 'URLs', 'PartID', 'ZPartNumber', 'ZCompanyName', 'LatestCompany', 'CompanyLC', 'ZLC', 'LastTimeBuyDate', 'LastShipDate', 'EndOfSupportDate', 'Obsolescence date', 'LC-change-Date', 'SourceType', 'ZURLSource', 'OnlineSource', 'OnlineSource', 'RevisionID', 'ProccessingDate', 'LastCheckDate', 'Comment', 'Reason', 'FamilyBasePart', 'OtherSource', 'OfflineSource', 'OtherRevisionID', 'WebExtractorPart', 'SourceName', 'Distributer', 'SourceTypeDetail', 'MaskID', 'LCCode', 'LCCodeNew', 'LastKnown-date', 'Cs Status', 'LcCustomer', 'CSCount', 'WorkedBy', 'HistoryStatus', 'Family-ZLC', 'Mask LC', 'CreatedBy', 'CreatedDate', 'ModifiedBy', 'ModifiedDate', 'FamilyName', 'OnlineURL', 'LocalURL', 'ProductName', 'Part Mask', 'PartCategory', 'PartStatus', 'PartCreatedDate', 'Common Signature', 'Part Signature', 'DatasheetOnline', 'DatasheetLocal', 'Status']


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
                    progress_cb(f"{label}: قراءة {i:,} صف...")
        return rows

    if ext == ".xlsb":
        wb = CalamineWorkbook.from_path(path)
        sheet_name = wb.sheet_names[0]
        raw = wb.get_sheet_by_name(sheet_name).to_python()
        if progress_cb:
            progress_cb(f"{label}: تم تحميل {len(raw):,} صف من {sheet_name}")
        return [list(r) for r in raw]

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = []
    for i, r in enumerate(ws.iter_rows(values_only=True)):
        rows.append(list(r))
        if progress_cb and i % 25000 == 0:
            progress_cb(f"{label}: قراءة {i:,} صف...")
    wb.close()
    return rows


def duplicate_column_adjacent(header, rows, col_name="OnlineSource"):
    """
    تكرار عمود OnlineSource بجواره مباشرة في ملف الماستر بنفس الاسم والمحتوى
    (بدون حذف أي صف أو نقل العمود إلى نهاية الملف).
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


def build_positional_maps(src_header):
    """
    بناء خرائط فهارس دقيقة بدون تخمين أو دمج أسماء غير متطابقة:
    - exact_map: تطابق تام بالاسم (مع مراعاة ترتيب التكرارات مثل Status / Status.1)
    - occurrence_queues: قائمة فهارس لكل اسم عمود بالترتيب
    """
    occurrences = {}
    for i, h in enumerate(src_header):
        name = "" if h is None else str(h).strip()
        occurrences.setdefault(name, []).append(i)
    return occurrences


def build_target_col_sources(src_header):
    """
    إرجاع قائمة بطول 80 تحدد لكل عمود في Book6 الفهرس المقابل له في الملف المصدر
    (أو -1 إذا لم يكن العمود موجودًا في المصدر)، مع معالجة الأعمدة المكررة بالترتيب.
    """
    occ = build_positional_maps(src_header)
    used_counts = {}
    col_sources = []

    # أولًا: نطابق الأعمدة ذات الأسماء الفريدة بالاسم الدقيق
    # وثانيًا: للأعمدة المكررة (مثل Status, Comment, Final Status, OnlineSource) نأخذ الظهور التالي بالترتيب
    for t_idx, t_name in enumerate(BOOK6_TEMPLATE_HEADERS):
        key = "" if t_name is None else str(t_name).strip()
        # إزالة لاحقة .1 إن وجدت فقط للبحث عن الاسم الأصلي في المصدر
        candidates = occ.get(key, [])
        if not candidates and "." in key:
            base = key.rsplit(".", 1)[0]
            candidates = occ.get(base, [])

        c_idx = used_counts.get(key, 0)
        if c_idx < len(candidates):
            col_sources.append(candidates[c_idx])
            used_counts[key] = c_idx + 1
        else:
            col_sources.append(-1)

    return col_sources


def copy_exact_row(src_row, col_sources, flag_value=None, force_online_source_dup=False):
    """
    نقل قيم الصف كما هي من الفهارس المحددة بدون أي تأليف أو تعويض من أعمدة أخرى.
    """
    out = [""] * len(BOOK6_TEMPLATE_HEADERS)
    for t_idx, s_idx in enumerate(col_sources):
        if 0 <= s_idx < len(src_row):
            val = src_row[s_idx]
            out[t_idx] = "" if val is None else val

    if force_online_source_dup and len(out) > 38:
        out[38] = out[37]

    if flag_value is not None and len(out) > 9:
        out[9] = flag_value

    return out


def run_merge(prev_path, curr_path, master_path, out_path, log_cb, prog_cb, done_cb):
    try:
        log_cb("بدء قراءة ملف الأسبوع الماضي...")
        prev_rows = read_sheet_rows(prev_path, log_cb, "الأسبوع الماضي")
        if not prev_rows:
            raise ValueError("ملف الأسبوع الماضي فارغ.")

        prev_header = [str(h).strip() if h is not None else "" for h in prev_rows[0]]
        if "PartID" not in prev_header:
            raise ValueError("عمود PartID غير موجود في ملف الأسبوع الماضي.")
        prev_pid_idx = prev_header.index("PartID")
        prev_col_sources = build_target_col_sources(prev_header)

        prev_map = {}
        for r in prev_rows[1:]:
            if not r:
                continue
            pid = norm_key(r[prev_pid_idx] if prev_pid_idx < len(r) else "")
            if pid and pid not in prev_map:
                prev_map[pid] = r

        del prev_rows
        log_cb(f"تمت فهرسة {len(prev_map):,} سجل فريد من الأسبوع الماضي.")

        master_map = {}
        master_header = []
        master_col_sources = []
        if master_path:
            log_cb("بدء قراءة ملف الماستر (LCMasterInput)...")
            master_rows = read_sheet_rows(master_path, log_cb, "الماستر")
            if not master_rows:
                raise ValueError("ملف الماستر فارغ.")
            master_header = [str(h).strip() if h is not None else "" for h in master_rows[0]]
            if "PartID" not in master_header:
                raise ValueError("عمود PartID غير موجود في ملف الماستر.")

            m_data_rows = master_rows[1:]
            master_header, m_data_rows = duplicate_column_adjacent(master_header, m_data_rows, "OnlineSource")
            m_pid_idx = master_header.index("PartID")
            master_col_sources = build_target_col_sources(master_header)

            for r in m_data_rows:
                if not r:
                    continue
                pid = norm_key(r[m_pid_idx] if m_pid_idx < len(r) else "")
                if pid and pid not in master_map:
                    master_map[pid] = r

            del master_rows, m_data_rows
            log_cb(f"تمت فهرسة {len(master_map):,} سجل من الماستر بعد تكرار OnlineSource بجواره.")

        log_cb("بدء قراءة ملف الأسبوع الحالي...")
        curr_rows = read_sheet_rows(curr_path, log_cb, "الأسبوع الحالي")
        if not curr_rows:
            raise ValueError("ملف الأسبوع الحالي فارغ.")

        curr_header = [str(h).strip() if h is not None else "" for h in curr_rows[0]]
        if "PartID" not in curr_header:
            raise ValueError("عمود PartID غير موجود في ملف الأسبوع الحالي.")
        curr_pid_idx = curr_header.index("PartID")
        curr_col_sources = build_target_col_sources(curr_header)

        out_header = list(BOOK6_TEMPLATE_HEADERS)
        matched_count = 0
        new_count = 0
        master_matched = 0
        total = max(len(curr_rows) - 1, 1)

        def build_row(r):
            nonlocal matched_count, new_count, master_matched
            pid = norm_key(r[curr_pid_idx] if curr_pid_idx < len(r) else "")

            # 1) Back: نقل بيانات الصف من ملف الأسبوع الماضي كما هي بدون تأليف
            if pid and pid in prev_map:
                matched_count += 1
                return copy_exact_row(prev_map[pid], prev_col_sources, flag_value="Back", force_online_source_dup=False)

            # 2) New: نقل بيانات الصف من ملف الماستر (بعد تكرار OnlineSource) بدون تأليف
            new_count += 1
            if master_path and pid in master_map:
                master_matched += 1
                return copy_exact_row(master_map[pid], master_col_sources, flag_value="New", force_online_source_dup=True)

            # احتياط: نقل صف الأسبوع الحالي كما هو بدون تأليف
            return copy_exact_row(r, curr_col_sources, flag_value="New", force_online_source_dup=False)

        out_ext = os.path.splitext(out_path)[1].lower()
        if out_ext == ".txt":
            with open(out_path, "w", encoding="utf-8-sig", newline="") as f:
                f.write("\t".join("" if v is None else str(v) for v in out_header) + "\n")
                for idx, r in enumerate(curr_rows[1:], start=1):
                    row_out = build_row(r)
                    f.write("\t".join("" if v is None else str(v) for v in row_out) + "\n")
                    if idx % 10000 == 0:
                        prog_cb((idx / total) * 100)
                        log_cb(f"معالجة {idx:,} / {total:,}...")
        else:
            wb_out = openpyxl.Workbook(write_only=True)
            ws_out = wb_out.create_sheet(title="Sheet1")
            ws_out.append(out_header)

            for idx, r in enumerate(curr_rows[1:], start=1):
                ws_out.append(build_row(r))
                if idx % 10000 == 0:
                    prog_cb((idx / total) * 100)
                    log_cb(f"معالجة {idx:,} / {total:,}...")

            wb_out.save(out_path)
            wb_out.close()

        prog_cb(100)
        summary = (
            f"اكتمل الدمج بنجاح!\n"
            f"الإجمالي: {matched_count + new_count:,} | "
            f"Back: {matched_count:,} | "
            f"New: {new_count:,} (من الماستر: {master_matched:,})"
        )
        log_cb(summary.replace("\n", " | "))
        done_cb(True, summary)
    except Exception as e:
        log_cb(f"خطأ: {e}")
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
            text="دمج تقارير الأسبوع (نقل مباشر من كل ملف بدون تأليف - هيدر Book6)",
            font=("Segoe UI", 12, "bold"),
            bg="#F8FAFC",
            fg="#0F172A",
        ).pack(pady=(14, 8))

        self._file_row("ملف الأسبوع الماضي (.xlsb / .xlsx / .txt):", self.prev_var, self._pick_prev).pack(fill="x", **pad)
        self._file_row("ملف الأسبوع الحالي (.xlsx / .xlsb / .txt):", self.curr_var, self._pick_curr).pack(fill="x", **pad)
        self._file_row("ملف الماستر للـ New (.xlsx / .xlsb / .txt):", self.master_var, self._pick_master).pack(fill="x", **pad)
        self._file_row("ملف الإخراج (.xlsx أو .txt):", self.out_var, self._pick_out, save=True).pack(fill="x", **pad)

        self.run_btn = tk.Button(
            self,
            text="تشغيل الدمج",
            font=("Segoe UI", 11, "bold"),
            bg="#2563EB",
            fg="white",
            relief="flat",
            padx=20,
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
        tk.Button(row, text="حفظ باسم" if save else "اختيار", command=cmd, bg="#E2E8F0", relief="flat", padx=12).pack(side="left", padx=(6, 0))
        return frame

    def _pick_prev(self):
        p = filedialog.askopenfilename(filetypes=[("Reports", "*.xlsb *.xlsx *.csv *.txt"), ("All", "*.*")])
        if p:
            self.prev_var.set(p)

    def _pick_curr(self):
        p = filedialog.askopenfilename(filetypes=[("Reports", "*.xlsx *.xlsb *.csv *.txt"), ("All", "*.*")])
        if p:
            self.curr_var.set(p)
            if not self.out_var.get():
                base = os.path.splitext(p)[0]
                self.out_var.set(f"{base}_Merged.xlsx")

    def _pick_master(self):
        p = filedialog.askopenfilename(filetypes=[("Master Excel/Text", "*.xlsx *.xlsb *.csv *.txt"), ("All", "*.*")])
        if p:
            self.master_var.set(p)

    def _pick_out(self):
        p = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx"), ("Tab-Delimited TXT", "*.txt")])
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
                messagebox.showinfo("تم", msg)
            else:
                messagebox.showerror("خطأ", msg)
        self.after(0, _ui)

    def _start(self):
        prev_p = self.prev_var.get().strip()
        curr_p = self.curr_var.get().strip()
        master_p = self.master_var.get().strip()
        out_p = self.out_var.get().strip()
        if not prev_p or not curr_p or not out_p:
            messagebox.showwarning("تنبيه", "اختر ملف الأسبوع الماضي، ملف الأسبوع الحالي، ومسار الإخراج.")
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
