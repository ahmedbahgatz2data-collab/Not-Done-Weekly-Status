import os
import time
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import openpyxl
from python_calamine import CalamineWorkbook

try:
    import pyarrow as pa
    import pyarrow.parquet as pq
    HAS_PYARROW = True
except ImportError:
    HAS_PYARROW = False

try:
    import xlsxwriter
    HAS_XLSXWRITER = True
except ImportError:
    HAS_XLSXWRITER = False

BOOK6_TEMPLATE_HEADERS = [
    'Zpart', 'ZSupplier', 'Z Company Latest', 'Product Line', 'DataSheet', 'PartID', 'Lifecycle', 'Pri', '&& ', 'Flag',
    'rep', 'XX', 'XX', 'LW-Status', 'Status', 'Tool', 'Side', 'Mapping', 'Module Name', 'Final Status',
    'Final Comment', 'Final Status', 'Comment', 'URLs', 'PartID', 'ZPartNumber', 'ZCompanyName', 'LatestCompany', 'CompanyLC', 'ZLC',
    'LastTimeBuyDate', 'LastShipDate', 'EndOfSupportDate', 'Obsolescence date', 'LC-change-Date', 'SourceType', 'ZURLSource', 'OnlineSource', 'OnlineSource', 'RevisionID',
    'ProccessingDate', 'LastCheckDate', 'Comment', 'Reason', 'FamilyBasePart', 'OtherSource', 'OfflineSource', 'OtherRevisionID', 'WebExtractorPart', 'SourceName',
    'Distributer', 'SourceTypeDetail', 'MaskID', 'LCCode', 'LCCodeNew', 'LastKnown-date', 'Cs Status', 'LcCustomer', 'CSCount', 'WorkedBy',
    'HistoryStatus', 'Family-ZLC', 'Mask LC', 'CreatedBy', 'CreatedDate', 'ModifiedBy', 'ModifiedDate', 'FamilyName', 'OnlineURL', 'LocalURL',
    'ProductName', 'Part Mask', 'PartCategory', 'PartStatus', 'PartCreatedDate', 'Common Signature', 'Part Signature', 'DatasheetOnline', 'DatasheetLocal', 'Status'
]

TARGET_LEN = len(BOOK6_TEMPLATE_HEADERS)  # 80 columns (A..CB)
MASTER_START_IDX = 24  # Column Y (PartID)
FLAG_IDX = 9           # Column J (Flag)
BOOK6_ONLINE_IDX_1 = 37  # AL
BOOK6_ONLINE_IDX_2 = 38  # AM


def norm_key(val):
    if val is None or val == "":
        return ""
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float):
        return str(int(val)) if val.is_integer() else str(val).strip()
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s


def clean_part_id(val):
    if val is None or val == "":
        return ""
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float):
        return str(int(val)) if val.is_integer() else str(val).strip()
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s


def read_sheet_rows_fast(path, log_cb=None, label=""):
    t0 = time.perf_counter()
    ext = os.path.splitext(path)[1].lower()

    if ext == ".parquet" and HAS_PYARROW:
        table = pq.read_table(path)
        header = table.column_names
        cols = [table[c].to_pylist() for c in header]
        rows = [header] + [list(r) for r in zip(*cols)]
        if log_cb:
            log_cb(f"{label}: Loaded {len(rows):,} rows in {time.perf_counter() - t0:.2f}s (parquet).")
        return rows

    if ext in (".txt", ".csv"):
        sep = "\t" if ext == ".txt" else ","
        with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
            rows = [line.rstrip("\r\n").split(sep) for line in f]
        if log_cb:
            log_cb(f"{label}: Loaded {len(rows):,} rows in {time.perf_counter() - t0:.2f}s (text).")
        return rows

    if ext in (".xlsx", ".xlsb", ".xlsm", ".xls"):
        try:
            wb = CalamineWorkbook.from_path(path)
            sheet_name = wb.sheet_names[0]
            rows = wb.get_sheet_by_name(sheet_name).to_python()
            if log_cb:
                log_cb(f"{label}: Loaded {len(rows):,} rows from '{sheet_name}' in {time.perf_counter() - t0:.2f}s (calamine).")
            return rows
        except Exception as e:
            if log_cb:
                log_cb(f"{label}: Calamine fallback ({e}), using openpyxl...")

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if log_cb:
        log_cb(f"{label}: Loaded {len(rows):,} rows in {time.perf_counter() - t0:.2f}s (openpyxl).")
    return rows


def write_parquet_rows(out_path, header, rows, log_cb=None):
    if not HAS_PYARROW:
        raise RuntimeError("pyarrow is not installed. Install pyarrow or export as .txt / .xlsx.")
    t0 = time.perf_counter()
    tmp_path = out_path + ".tmp.parquet"
    ncols = len(header)
    # Deduplicate column names for Parquet schema while preserving order
    seen = {}
    safe_names = []
    for h in header:
        name = str(h).strip() if h is not None and str(h).strip() != "" else "Col"
        cnt = seen.get(name, 0)
        safe_names.append(name if cnt == 0 else f"{name}_{cnt+1}")
        seen[name] = cnt + 1

    col_arrays = [[] for _ in range(ncols)]
    part_cols = {i for i, h in enumerate(header) if str(h).strip() == "PartID"}
    for r in rows:
        for c in range(ncols):
            v = r[c] if c < len(r) else ""
            if v is None:
                col_arrays[c].append("")
            elif c in part_cols:
                col_arrays[c].append(clean_part_id(v))
            else:
                col_arrays[c].append(str(v))

    table = pa.table({safe_names[c]: pa.array(col_arrays[c], type=pa.string()) for c in range(ncols)})
    pq.write_table(table, tmp_path, compression="zstd")
    os.replace(tmp_path, out_path)
    if log_cb:
        log_cb(f"Saved Parquet ({len(rows):,} rows, zstd) in {time.perf_counter() - t0:.2f}s.")


def write_txt_rows(out_path, header, rows, log_cb=None):
    t0 = time.perf_counter()
    tmp_path = out_path + ".tmp"
    with open(tmp_path, "w", encoding="utf-8-sig", newline="") as f:
        f.write("\t".join("" if v is None else str(v) for v in header) + "\n")
        chunk = []
        total = len(rows)
        for idx, r in enumerate(rows, start=1):
            chunk.append("\t".join("" if v is None else str(v) for v in r) + "\n")
            if len(chunk) >= 5000:
                f.writelines(chunk)
                chunk.clear()
                if log_cb and idx % 50000 == 0:
                    log_cb(f"Writing TXT... {idx:,}/{total:,} rows")
        if chunk:
            f.writelines(chunk)
    os.replace(tmp_path, out_path)
    if log_cb:
        log_cb(f"Saved TXT ({len(rows):,} rows) in {time.perf_counter() - t0:.2f}s.")


def _split_xlsx_chunks(out_path, header, rows, max_rows_per_file, sheet_name, log_cb, prog_cb, prog_start, prog_end, engine="xlsxwriter"):
    base, ext = os.path.splitext(out_path)
    total = len(rows)
    parts = []
    t0 = time.perf_counter()
    num_parts = max(1, (total + max_rows_per_file - 1) // max_rows_per_file)

    for p_idx in range(num_parts):
        start = p_idx * max_rows_per_file
        end = min(start + max_rows_per_file, total)
        part_path = f"{base}_part{p_idx + 1}_of_{num_parts}{ext}"
        tmp_path = part_path + ".tmp.xlsx"

        if engine == "xlsxwriter" and HAS_XLSXWRITER:
            wb = xlsxwriter.Workbook(tmp_path, {"constant_memory": False, "strings_to_formulas": False, "strings_to_urls": False})
            ws = wb.add_worksheet(sheet_name)
            ws.write_row(0, 0, ["" if v is None else str(v) for v in header])
            for r_i, r in enumerate(rows[start:end], start=1):
                ws.write_row(r_i, 0, ["" if v is None else str(v) for v in r])
            wb.close()
        else:
            wb_out = openpyxl.Workbook(write_only=True)
            ws_out = wb_out.create_sheet(title=sheet_name)
            ws_out.append(["" if v is None else v for v in header])
            for r in rows[start:end]:
                ws_out.append(["" if v is None else v for v in r])
            wb_out.save(tmp_path)
            wb_out.close()

        os.replace(tmp_path, part_path)
        parts.append(part_path)

        if log_cb:
            log_cb(f"Saved part {p_idx + 1}/{num_parts} ({end - start:,} rows) in {time.perf_counter() - t0:.1f}s ({engine}).")
        if prog_cb:
            prog_cb(prog_start + ((p_idx + 1) / num_parts) * (prog_end - prog_start))
    return parts


def write_xlsx_rows_atomic(
    out_path,
    header,
    rows,
    sheet_name="Sheet1",
    log_cb=None,
    prog_cb=None,
    prog_start=80,
    prog_end=98,
    max_rows_per_file=0,
    engine="xlsxwriter",
):
    total = len(rows)
    if max_rows_per_file and max_rows_per_file > 0 and total > max_rows_per_file:
        if log_cb:
            log_cb(f"Large XLSX detected ({total:,} rows). Splitting into chunks of {max_rows_per_file:,} rows ({engine})...")
        return _split_xlsx_chunks(
            out_path, header, rows, max_rows_per_file, sheet_name, log_cb, prog_cb, prog_start, prog_end, engine=engine
        )

    t0 = time.perf_counter()
    tmp_path = out_path + ".tmp.xlsx"
    if engine == "xlsxwriter" and HAS_XLSXWRITER:
        wb = xlsxwriter.Workbook(tmp_path, {"constant_memory": False, "strings_to_formulas": False, "strings_to_urls": False})
        ws = wb.add_worksheet(sheet_name)
        ws.write_row(0, 0, ["" if v is None else str(v) for v in header])
        step = 25000
        for idx, r in enumerate(rows, start=1):
            ws.write_row(idx, 0, ["" if v is None else str(v) for v in r])
            if idx % step == 0:
                if log_cb:
                    log_cb(f"Wrote {idx:,}/{total:,} rows to XLSX ({time.perf_counter() - t0:.1f}s)...")
                if prog_cb and total > 0:
                    prog_cb(prog_start + (idx / total) * (prog_end - prog_start))
        wb.close()
        os.replace(tmp_path, out_path)
        if log_cb:
            log_cb(f"Saved XLSX ({total:,} rows) in {time.perf_counter() - t0:.2f}s (xlsxwriter).")
        return [out_path]

    wb_out = openpyxl.Workbook(write_only=True)
    ws_out = wb_out.create_sheet(title=sheet_name)
    ws_out.append(["" if v is None else v for v in header])
    step = 25000
    for idx, r in enumerate(rows, start=1):
        ws_out.append(["" if v is None else v for v in r])
        if idx % step == 0:
            if log_cb:
                log_cb(f"Appended {idx:,}/{total:,} rows to XLSX ({time.perf_counter() - t0:.1f}s)...")
            if prog_cb and total > 0:
                prog_cb(prog_start + (idx / total) * (prog_end - prog_start))
    wb_out.save(tmp_path)
    wb_out.close()
    os.replace(tmp_path, out_path)
    if log_cb:
        log_cb(f"Saved XLSX ({total:,} rows) in {time.perf_counter() - t0:.2f}s (openpyxl write_only).")
    return [out_path]


def write_rows_fast(out_path, header, rows, sheet_name="Sheet1", log_cb=None, prog_cb=None, prog_start=80, prog_end=98, engine="xlsxwriter"):
    out_ext = os.path.splitext(out_path)[1].lower()
    if out_ext == ".parquet":
        write_parquet_rows(out_path, header, rows, log_cb=log_cb)
        if prog_cb:
            prog_cb(prog_end)
        return
    if out_ext == ".txt":
        write_txt_rows(out_path, header, rows, log_cb=log_cb)
        if prog_cb:
            prog_cb(prog_end)
        return
    write_xlsx_rows_atomic(
        out_path,
        header,
        rows,
        sheet_name=sheet_name,
        log_cb=log_cb,
        prog_cb=prog_cb,
        prog_start=prog_start,
        prog_end=prog_end,
        engine=engine,
    )


def convert_file_to_xlsx(src_path, xlsx_path, log_cb, prog_cb, done_cb, max_rows_per_file=0, engine="xlsxwriter"):
    t_all = time.perf_counter()
    try:
        rows = read_sheet_rows_fast(src_path, log_cb, "Source")
        if not rows:
            raise ValueError("Source file is empty.")
        header = rows[0]
        data = rows[1:]
        del rows
        prog_cb(25)
        parts = write_xlsx_rows_atomic(
            xlsx_path,
            header,
            data,
            sheet_name="Sheet1",
            log_cb=log_cb,
            prog_cb=prog_cb,
            prog_start=25,
            prog_end=98,
            max_rows_per_file=max_rows_per_file,
            engine=engine,
        )
        prog_cb(100)
        joined = "\n".join(parts)
        summary = f"Converted to XLSX ({engine}) in {time.perf_counter() - t_all:.2f}s!\nSaved ({len(parts)} file(s)):\n{joined}"
        log_cb(summary.replace("\n", " | "))
        done_cb(True, summary)
    except Exception as e:
        log_cb(f"ERROR: {e}")
        done_cb(False, str(e))


def duplicate_column_adjacent(header, rows, col_name="OnlineSource"):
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


def build_back_row(prev_row):
    out = [""] * TARGET_LEN
    n = min(len(prev_row), TARGET_LEN)
    for i in range(n):
        v = prev_row[i]
        out[i] = "" if v is None else v
    out[FLAG_IDX] = "Back"
    if out[5] != "":
        out[5] = clean_part_id(out[5])
    if out[MASTER_START_IDX] != "":
        out[MASTER_START_IDX] = clean_part_id(out[MASTER_START_IDX])
    return out


def build_new_row_exact(curr_row, master_row_dup):
    out = [""] * TARGET_LEN
    lc = min(len(curr_row), MASTER_START_IDX)
    for i in range(lc):
        v = curr_row[i]
        out[i] = "" if v is None else v
    out[FLAG_IDX] = "New"

    if master_row_dup is not None:
        max_copy = min(len(master_row_dup), TARGET_LEN - MASTER_START_IDX)
        for j in range(max_copy):
            v = master_row_dup[j]
            out[MASTER_START_IDX + j] = "" if v is None else v
        if BOOK6_ONLINE_IDX_1 < TARGET_LEN and BOOK6_ONLINE_IDX_2 < TARGET_LEN:
            if out[BOOK6_ONLINE_IDX_1] != "" and out[BOOK6_ONLINE_IDX_2] == "":
                out[BOOK6_ONLINE_IDX_2] = out[BOOK6_ONLINE_IDX_1]
            elif out[BOOK6_ONLINE_IDX_2] != "" and out[BOOK6_ONLINE_IDX_1] == "":
                out[BOOK6_ONLINE_IDX_1] = out[BOOK6_ONLINE_IDX_2]

    if out[5] != "":
        out[5] = clean_part_id(out[5])
    if out[MASTER_START_IDX] != "":
        out[MASTER_START_IDX] = clean_part_id(out[MASTER_START_IDX])
    return out


def run_extract_new(prev_path, curr_path, new_out_path, log_cb, prog_cb, done_cb):
    t_all = time.perf_counter()
    try:
        prev_rows = read_sheet_rows_fast(prev_path, log_cb, "Last Week")
        if not prev_rows:
            raise ValueError("Last Week file is empty.")
        prev_header = [str(h).strip() if h is not None else "" for h in prev_rows[0]]
        if "PartID" not in prev_header:
            raise ValueError("Column 'PartID' not found in Last Week file.")
        prev_pid_idx = prev_header.index("PartID")

        prev_pids = set()
        for r in prev_rows[1:]:
            if r and prev_pid_idx < len(r):
                pid = norm_key(r[prev_pid_idx])
                if pid:
                    prev_pids.add(pid)
        del prev_rows
        log_cb(f"Indexed {len(prev_pids):,} unique PartIDs from Last Week.")
        prog_cb(30)

        curr_rows = read_sheet_rows_fast(curr_path, log_cb, "Current Week")
        if not curr_rows:
            raise ValueError("Current Week file is empty.")
        curr_header = [str(h).strip() if h is not None else "" for h in curr_rows[0]]
        if "PartID" not in curr_header:
            raise ValueError("Column 'PartID' not found in Current Week file.")
        curr_pid_idx = curr_header.index("PartID")
        curr_data = curr_rows[1:]
        del curr_rows
        prog_cb(55)

        new_rows = []
        new_pids = []
        seen_new_pids = set()
        seen_curr_pids = set()
        back_count = 0
        dup_curr_count = 0

        for r in curr_data:
            if not r:
                continue
            pid = norm_key(r[curr_pid_idx]) if curr_pid_idx < len(r) else ""
            if pid:
                if pid in seen_curr_pids:
                    dup_curr_count += 1
                else:
                    seen_curr_pids.add(pid)

            if pid and pid in prev_pids:
                back_count += 1
            else:
                new_rows.append(r)
                if pid and pid not in seen_new_pids:
                    seen_new_pids.add(pid)
                    new_pids.append(pid)

        prog_cb(70)
        write_rows_fast(new_out_path, curr_header, new_rows, sheet_name="New_Rows", log_cb=log_cb, prog_cb=prog_cb, prog_start=70, prog_end=98)

        ids_path = os.path.splitext(new_out_path)[0] + "_PartIDs.txt"
        with open(ids_path, "w", encoding="utf-8") as f:
            f.write("\n".join(new_pids))

        prog_cb(100)
        elapsed = time.perf_counter() - t_all
        summary = (
            f"Stage 1 Complete in {elapsed:.2f}s!\n"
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
    t_all = time.perf_counter()
    try:
        curr_rows = read_sheet_rows_fast(curr_path, log_cb, "Current Week")
        if not curr_rows:
            raise ValueError("Current Week file is empty.")
        curr_header = [str(h).strip() if h is not None else "" for h in curr_rows[0]]
        if "PartID" not in curr_header:
            raise ValueError("Column 'PartID' not found in Current Week file.")
        curr_pid_idx = curr_header.index("PartID")
        curr_data = curr_rows[1:]
        del curr_rows

        needed_pids = set()
        curr_pids_list = []
        for r in curr_data:
            pid = norm_key(r[curr_pid_idx]) if (r and curr_pid_idx < len(r)) else ""
            curr_pids_list.append(pid)
            if pid:
                needed_pids.add(pid)
        prog_cb(20)

        prev_rows = read_sheet_rows_fast(prev_path, log_cb, "Last Week")
        if not prev_rows:
            raise ValueError("Last Week file is empty.")
        prev_header = [str(h).strip() if h is not None else "" for h in prev_rows[0]]
        if "PartID" not in prev_header:
            raise ValueError("Column 'PartID' not found in Last Week file.")
        prev_pid_idx = prev_header.index("PartID")

        prev_map = {}
        for r in prev_rows[1:]:
            if r and prev_pid_idx < len(r):
                pid = norm_key(r[prev_pid_idx])
                if pid in needed_pids and pid not in prev_map:
                    prev_map[pid] = r
        del prev_rows
        log_cb(f"Indexed {len(prev_map):,} matching PartIDs from Last Week.")
        prog_cb(45)

        new_needed_pids = needed_pids - prev_map.keys()
        master_map = {}
        if master_path and new_needed_pids:
            master_rows = read_sheet_rows_fast(master_path, log_cb, "Master")
            if not master_rows:
                raise ValueError("Master file is empty.")
            master_header = [str(h).strip() if h is not None else "" for h in master_rows[0]]
            if "PartID" not in master_header:
                raise ValueError("Column 'PartID' not found in Master file.")

            m_header_dup, m_data_dup = duplicate_column_adjacent(
                master_header, master_rows[1:], "OnlineSource"
            )
            del master_rows
            m_pid_idx = m_header_dup.index("PartID")

            for r in m_data_dup:
                if r and m_pid_idx < len(r):
                    pid = norm_key(r[m_pid_idx])
                    if pid in new_needed_pids and pid not in master_map:
                        master_map[pid] = r
            del m_data_dup
            log_cb(
                f"Indexed {len(master_map):,} matching New PartIDs from Master "
                f"({len(m_header_dup)} cols after duplicating OnlineSource adjacent)."
            )
        prog_cb(65)

        t_merge = time.perf_counter()
        out_rows = []
        matched_count = 0
        new_count = 0
        master_matched = 0
        missing_master_pids = []
        seen_missing = set()

        for r, pid in zip(curr_data, curr_pids_list):
            if pid and pid in prev_map:
                matched_count += 1
                out_rows.append(build_back_row(prev_map[pid]))
            else:
                new_count += 1
                m_row = master_map.get(pid) if (master_path and pid) else None
                if m_row is not None:
                    master_matched += 1
                elif master_path and pid and pid not in seen_missing:
                    seen_missing.add(pid)
                    missing_master_pids.append(pid)
                out_rows.append(build_new_row_exact(r, m_row))

        log_cb(f"Merged {len(out_rows):,} rows in {time.perf_counter() - t_merge:.2f}s.")
        prog_cb(78)

        write_rows_fast(
            out_path,
            BOOK6_TEMPLATE_HEADERS,
            out_rows,
            sheet_name="Sheet1",
            log_cb=log_cb,
            prog_cb=prog_cb,
            prog_start=78,
            prog_end=98,
        )

        missing_note = ""
        if missing_master_pids:
            miss_path = os.path.splitext(out_path)[0] + "_Missing_In_Master.txt"
            with open(miss_path, "w", encoding="utf-8") as f:
                f.write("\n".join(missing_master_pids))
            missing_note = f" | Missing in Master: {len(missing_master_pids):,} (saved: {miss_path})"

        prog_cb(100)
        elapsed = time.perf_counter() - t_all
        summary = (
            f"Merge Completed in {elapsed:.2f}s!\n"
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
        self.title("Weekly Report Merger v6 — Eng. Ahmed Bahgat")
        self.geometry("800x650")
        self.configure(bg="#F8FAFC")

        self.prev_var = tk.StringVar()
        self.curr_var = tk.StringVar()
        self.new_out_var = tk.StringVar()
        self.master_var = tk.StringVar()
        self.out_var = tk.StringVar()
        self.engine_var = tk.StringVar(value="xlsxwriter" if HAS_XLSXWRITER else "openpyxl")

        pad = {"padx": 14, "pady": 4}
        tk.Label(
            self,
            text="Weekly Report Merger v5 (Parquet/TXT Fast Merge + Safe XLSX Converter)",
            font=("Segoe UI", 12, "bold"),
            bg="#F8FAFC",
            fg="#0F172A",
        ).pack(pady=(10, 4))

        self._file_row("Last Week File (.parquet / .xlsb / .xlsx / .txt):", self.prev_var, self._pick_prev).pack(fill="x", **pad)
        self._file_row("Current Week File (.xlsx / .xlsb / .txt / .parquet):", self.curr_var, self._pick_curr).pack(fill="x", **pad)
        self._file_row("Stage 1 — New Rows Output (.parquet / .txt / .xlsx):", self.new_out_var, self._pick_new_out, save=True).pack(fill="x", **pad)
        self._file_row("Stage 2 — Master File for New Rows (.xlsx / .xlsb / .txt / .parquet):", self.master_var, self._pick_master).pack(fill="x", **pad)
        self._file_row("Stage 2 — Final Merged Output (.parquet fast / .txt / .xlsx):", self.out_var, self._pick_out, save=True).pack(fill="x", **pad)

        opt_row = tk.Frame(self, bg="#F8FAFC")
        opt_row.pack(fill="x", padx=14, pady=4)
        tk.Label(opt_row, text="XLSX Converter Engine:", bg="#F8FAFC", fg="#334155").pack(side="left")
        ttk.Combobox(opt_row, textvariable=self.engine_var, values=["xlsxwriter", "openpyxl"], state="readonly", width=14).pack(side="left", padx=6)

        btn_row = tk.Frame(self, bg="#F8FAFC")
        btn_row.pack(pady=8)

        self.extract_btn = tk.Button(
            btn_row, text="1. Export New Only", font=("Segoe UI", 10, "bold"),
            bg="#0F766E", fg="white", relief="flat", padx=14, pady=8, command=self._start_extract_new
        )
        self.extract_btn.pack(side="left", padx=5)

        self.run_btn = tk.Button(
            btn_row, text="2. Run Full Merge", font=("Segoe UI", 10, "bold"),
            bg="#2563EB", fg="white", relief="flat", padx=14, pady=8, command=self._start_merge
        )
        self.run_btn.pack(side="left", padx=5)

        self.convert_btn = tk.Button(
            btn_row, text="3. Convert to XLSX (Single File)", font=("Segoe UI", 10, "bold"),
            bg="#475569", fg="white", relief="flat", padx=14, pady=8, command=self._start_convert
        )
        self.convert_btn.pack(side="left", padx=5)

        self.prog = ttk.Progressbar(self, mode="determinate", maximum=100)
        self.prog.pack(fill="x", padx=16, pady=(0, 6))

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
        p = filedialog.askopenfilename(filetypes=[("Reports", "*.parquet *.xlsb *.xlsx *.csv *.txt"), ("All Files", "*.*")])
        if p:
            self.prev_var.set(p)

    def _pick_curr(self):
        p = filedialog.askopenfilename(filetypes=[("Reports", "*.xlsx *.xlsb *.parquet *.csv *.txt"), ("All Files", "*.*")])
        if p:
            self.curr_var.set(p)
            base = os.path.splitext(p)[0]
            default_ext = ".parquet" if HAS_PYARROW else ".txt"
            if not self.new_out_var.get():
                self.new_out_var.set(f"{base}_New_Only{default_ext}")
            if not self.out_var.get():
                self.out_var.set(f"{base}_Merged{default_ext}")

    def _pick_new_out(self):
        p = filedialog.asksaveasfilename(defaultextension=".parquet", filetypes=[("Parquet (Fastest)", "*.parquet"), ("Tab-Delimited TXT", "*.txt"), ("Excel Workbook", "*.xlsx")])
        if p:
            self.new_out_var.set(p)

    def _pick_master(self):
        p = filedialog.askopenfilename(filetypes=[("Master", "*.xlsx *.xlsb *.parquet *.csv *.txt"), ("All Files", "*.*")])
        if p:
            self.master_var.set(p)

    def _pick_out(self):
        p = filedialog.asksaveasfilename(defaultextension=".parquet", filetypes=[("Parquet (Fastest)", "*.parquet"), ("Tab-Delimited TXT", "*.txt"), ("Excel Workbook", "*.xlsx")])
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
        self.convert_btn.configure(state=state)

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

    def _start_convert(self):
        src_p = filedialog.askopenfilename(filetypes=[("Parquet / TXT", "*.parquet *.txt"), ("All Files", "*.*")])
        if not src_p:
            return
        default_xlsx = os.path.splitext(src_p)[0] + ".xlsx"
        xlsx_p = filedialog.asksaveasfilename(
            initialfile=os.path.basename(default_xlsx),
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not xlsx_p:
            return
        engine = self.engine_var.get()
        self._set_buttons(False)
        self.prog.configure(value=0)
        threading.Thread(
            target=convert_file_to_xlsx,
            args=(src_p, xlsx_p, self._append_log, self._set_prog, self._done, 0, engine),
            daemon=True,
        ).start()


if __name__ == "__main__":
    App().mainloop()
