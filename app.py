import os
import re
import math
import time
import datetime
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
PRI_COL_IDX = 7        # Column H (Pri)
FLAG_IDX = 9           # Column J (Flag)
STATUS_COL_IDX = 14    # Column O (Status)
TOOL_COL_IDX = 15      # Column P (Tool)
SIDE_COL_IDX = 16      # Column Q (Side)
ZLC_COL_IDX = 29       # Column AD (ZLC)
SOURCE_TYPE_IDX = 35   # Column AJ (SourceType)
LAST_CHECK_IDX = 41    # Column AP (LastCheckDate)
MAPPING_COL_IDX = 17   # Column R (Mapping)
MODULE_COL_IDX = 18    # Column S (Module Name)
ZCOMP_COL_IDX = 26     # Column AA (ZCompanyName)
LATEST_COMP_IDX = 27   # Column AB (LatestCompany)
BOOK6_ONLINE_IDX_1 = 37  # AL
BOOK6_ONLINE_IDX_2 = 38  # AM
FINAL_STATUS_1_IDX = 19    # Column T
FINAL_COMMENT_1_IDX = 20   # Column U
FINAL_STATUS_2_IDX = 21    # Column V
FINAL_COMMENT_2_IDX = 22   # Column W

DATE_COLUMNS_NORMALIZED = {
    "lasttimebuydate",
    "lastshipdate",
    "endofsupportdate",
    "obsolescence date",
    "lc-change-date",
    "proccessingdate",
    "lastcheckdate",
    "lastknown-date",
    "createddate",
    "modifieddate",
    "partcreateddate",
}
DATE_COL_INDICES = {
    i for i, h in enumerate(BOOK6_TEMPLATE_HEADERS)
    if str(h).strip().lower() in DATE_COLUMNS_NORMALIZED
}

_INT_DOT_ZERO_RE = re.compile(r"^(-?\d+)\.0$")
EXCEL_EPOCH = datetime.date(1899, 12, 30)


def _norm_company_key(val):
    if val is None:
        return ""
    s = str(val).strip()
    if not s:
        return ""
    return re.sub(r"\s+", " ", s).casefold()


def _parse_excel_serial_date(num):
    if not isinstance(num, (int, float)) or isinstance(num, bool):
        return None
    if not math.isfinite(num):
        return None
    if 20000 <= num <= 60000:
        days = int(num)
        dt = EXCEL_EPOCH + datetime.timedelta(days=days)
        frac = num - days
        if frac > 0:
            sec = int(round(frac * 86400))
            h, rem = divmod(sec, 3600)
            m, s = divmod(rem, 60)
            if h < 24:
                return datetime.datetime(dt.year, dt.month, dt.day, h, m, s)
        return datetime.datetime(dt.year, dt.month, dt.day)
    return None


def parse_date_value(val):
    if val is None or val == "":
        return None
    if isinstance(val, datetime.datetime):
        return val
    if isinstance(val, datetime.date):
        return datetime.datetime(val.year, val.month, val.day)
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return _parse_excel_serial_date(val)
    s = str(val).strip()
    if not s:
        return None
    fmts = (
        "%Y-%m-%d",
        "%Y-%m-%d %H:%M:%S",
        "%Y/%m/%d",
        "%m/%d/%Y",
        "%m/%d/%Y %H:%M:%S",
        "%d/%m/%Y",
        "%d-%b-%Y",
    )
    for fmt in fmts:
        try:
            return datetime.datetime.strptime(s[:19], fmt)
        except ValueError:
            continue
    return None


def preserve_raw_value(val, is_date_col=False):
    if val is None:
        return ""
    if is_date_col:
        dt = parse_date_value(val)
        if dt is not None:
            return dt
    if isinstance(val, datetime.datetime):
        return val
    if isinstance(val, datetime.date):
        return datetime.datetime(val.year, val.month, val.day)
    if isinstance(val, bool):
        return val
    if isinstance(val, int):
        return val
    if isinstance(val, float):
        if not math.isfinite(val):
            return ""
        if val.is_integer():
            return int(val)
        return val
    return val


def norm_key(val):
    if val is None or val == "":
        return ""
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float):
        if not math.isfinite(val):
            return ""
        return str(int(val)) if val.is_integer() else str(val).strip()
    s = str(val).strip()
    m = _INT_DOT_ZERO_RE.match(s)
    if m:
        return m.group(1)
    return s


def _cell_to_text_raw(val, is_date_col=False):
    v = preserve_raw_value(val, is_date_col=is_date_col)
    if v == "":
        return ""
    if isinstance(v, datetime.datetime):
        return v.strftime("%Y-%m-%d %H:%M:%S") if (v.hour or v.minute or v.second) else v.strftime("%Y-%m-%d")
    if isinstance(v, str):
        m = _INT_DOT_ZERO_RE.match(v.strip())
        if m:
            return m.group(1)
        return v
    return str(v)


def read_sheet_rows_fast(path, sheet_name=None, log_cb=None, label=""):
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
            target_sheet = sheet_name if (sheet_name and sheet_name in wb.sheet_names) else wb.sheet_names[0]
            rows = wb.get_sheet_by_name(target_sheet).to_python()
            if log_cb:
                log_cb(f"{label}: Loaded {len(rows):,} rows from '{target_sheet}' in {time.perf_counter() - t0:.2f}s (calamine).")
            return rows
        except Exception as e:
            if log_cb:
                log_cb(f"{label}: Calamine fallback ({e}), using openpyxl...")

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet_name] if (sheet_name and sheet_name in wb.sheetnames) else wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if log_cb:
        log_cb(f"{label}: Loaded {len(rows):,} rows in {time.perf_counter() - t0:.2f}s (openpyxl).")
    return rows


def write_txt_rows(out_path, header, rows, log_cb=None):
    t0 = time.perf_counter()
    tmp_path = out_path + ".tmp"
    with open(tmp_path, "w", encoding="utf-8-sig", newline="") as f:
        f.write("\t".join("" if v is None else str(v) for v in header) + "\n")
        chunk = []
        total = len(rows)
        for idx, r in enumerate(rows, start=1):
            vals = [_cell_to_text_raw(r[c] if c < len(r) else "", is_date_col=(c in DATE_COL_INDICES)) for c in range(len(header))]
            chunk.append("\t".join(vals) + "\n")
            if len(chunk) >= 5000:
                f.writelines(chunk)
                chunk.clear()
        if chunk:
            f.writelines(chunk)
    os.replace(tmp_path, out_path)
    if log_cb:
        log_cb(f"Saved TXT ({len(rows):,} rows) in {time.perf_counter() - t0:.2f}s.")


def write_parquet_rows(out_path, header, rows, log_cb=None):
    if not HAS_PYARROW:
        raise RuntimeError("pyarrow is not installed.")
    t0 = time.perf_counter()
    tmp_path = out_path + ".tmp.parquet"
    ncols = len(header)
    seen = {}
    safe_names = []
    for h in header:
        name = str(h).strip() if h is not None and str(h).strip() != "" else "Col"
        cnt = seen.get(name, 0)
        safe_names.append(name if cnt == 0 else f"{name}_{cnt+1}")
        seen[name] = cnt + 1

    col_arrays = [[] for _ in range(ncols)]
    for r in rows:
        for c in range(ncols):
            v = r[c] if c < len(r) else ""
            col_arrays[c].append(_cell_to_text_raw(v, is_date_col=(c in DATE_COL_INDICES)))

    table = pa.table({safe_names[c]: pa.array(col_arrays[c], type=pa.string()) for c in range(ncols)})
    pq.write_table(table, tmp_path, compression="zstd")
    os.replace(tmp_path, out_path)
    if log_cb:
        log_cb(f"Saved Parquet cache ({len(rows):,} rows, zstd) in {time.perf_counter() - t0:.2f}s.")


def write_xlsx_single_atomic(
    out_path,
    header,
    rows,
    sheet_name="Sheet1",
    log_cb=None,
    prog_cb=None,
    prog_start=75,
    prog_end=99,
    engine="xlsxwriter",
    summary_rows=None,
    monthly_summary_rows=None,
):
    t0 = time.perf_counter()
    total = len(rows)
    tmp_path = out_path + ".tmp.xlsx"

    if engine == "xlsxwriter" and HAS_XLSXWRITER:
        wb = xlsxwriter.Workbook(
            tmp_path,
            {
                "constant_memory": False,
                "strings_to_formulas": False,
                "strings_to_urls": False,
                "nan_inf_to_errors": False,
                "default_date_format": "yyyy-mm-dd",
            },
        )
        ws = wb.add_worksheet(sheet_name)
        date_fmt = wb.add_format({"num_format": "yyyy-mm-dd"})
        ws.write_row(0, 0, [preserve_raw_value(v) for v in header])

        step = 25000
        for idx, r in enumerate(rows, start=1):
            row_vals = [
                preserve_raw_value(r[c] if c < len(r) else "", is_date_col=(c in DATE_COL_INDICES))
                for c in range(len(header))
            ]
            ws.write_row(idx, 0, row_vals)
            for c_idx in DATE_COL_INDICES:
                if c_idx < len(row_vals) and isinstance(row_vals[c_idx], datetime.datetime):
                    ws.write_datetime(idx, c_idx, row_vals[c_idx], date_fmt)
            if idx % step == 0:
                elapsed = time.perf_counter() - t0
                rate = idx / elapsed if elapsed > 0 else 0
                eta = (total - idx) / rate if rate > 0 else 0
                if log_cb:
                    log_cb(f"Writing XLSX: {idx:,}/{total:,} ({rate:,.0f} rows/s | ETA {eta:.0f}s)")
                if prog_cb and total > 0:
                    prog_cb(prog_start + (idx / total) * (prog_end - prog_start))
        if summary_rows:
            ws_sum = wb.add_worksheet("Summary")
            hdr_top = wb.add_format({"bold": True, "align": "center", "valign": "vcenter", "bg_color": "#1E293B", "font_color": "#FFFFFF", "border": 1})
            hdr_sub = wb.add_format({"bold": True, "align": "center", "bg_color": "#E2E8F0", "font_color": "#0F172A", "border": 1})
            num_fmt = wb.add_format({"num_format": "#,##0", "border": 1, "align": "right"})
            txt_fmt = wb.add_format({"border": 1, "align": "left"})
            tot_txt_fmt = wb.add_format({"bold": True, "bg_color": "#F1F5F9", "border": 1, "align": "left"})
            tot_num_fmt = wb.add_format({"bold": True, "bg_color": "#F1F5F9", "num_format": "#,##0", "border": 1, "align": "right"})

            ws_sum.merge_range(0, 2, 0, 4, "Total", hdr_top)
            ws_sum.merge_range(0, 5, 0, 7, "Pri", hdr_top)
            sub_headers = ["Date", "SourceType", "Grand Total", "BACK", "New", "Grand Total", "BACK", "New"]
            ws_sum.write_row(1, 0, sub_headers, hdr_sub)

            for r_i, srow in enumerate(summary_rows, start=2):
                is_gt = (srow[1] == "Grand Total")
                t_f = tot_txt_fmt if is_gt else txt_fmt
                n_f = tot_num_fmt if is_gt else num_fmt
                ws_sum.write(r_i, 0, srow[0], t_f)
                ws_sum.write(r_i, 1, srow[1], t_f)
                for c_i in range(2, 8):
                    ws_sum.write_number(r_i, c_i, srow[c_i], n_f)

            ws_sum.set_column(0, 0, 14)
            ws_sum.set_column(1, 1, 16)
            ws_sum.set_column(2, 7, 13)
            if log_cb:
                log_cb("Added styled 'Summary' tab (Total & Pri by SourceType).")
        if monthly_summary_rows:
            ws_mon = wb.add_worksheet("Monthly_Summary")
            m_top = wb.add_format({"bold": True, "align": "center", "valign": "vcenter", "bg_color": "#1E293B", "font_color": "#FFFFFF", "border": 1})
            m_sub = wb.add_format({"bold": True, "align": "center", "bg_color": "#E2E8F0", "font_color": "#0F172A", "border": 1})
            m_num = wb.add_format({"num_format": "#,##0", "border": 1, "align": "right"})
            m_txt = wb.add_format({"border": 1, "align": "left"})
            m_tot_txt = wb.add_format({"bold": True, "bg_color": "#F1F5F9", "border": 1, "align": "left"})
            m_tot_num = wb.add_format({"bold": True, "bg_color": "#F1F5F9", "num_format": "#,##0", "border": 1, "align": "right"})

            ws_mon.write(0, 0, "Date", m_top)
            ws_mon.write(0, 1, "Flag", m_top)
            ws_mon.write(0, 2, "Grand Total", m_top)
            ws_mon.merge_range(0, 3, 0, 4, "Backlog", m_top)
            ws_mon.merge_range(0, 5, 0, 6, "NewAdd", m_top)
            m_sub_headers = ["Date", "Month", "Total", "LC Side", "Sourcing Side", "LC Side", "Sourcing Side"]
            ws_mon.write_row(1, 0, m_sub_headers, m_sub)

            for r_i, mrow in enumerate(monthly_summary_rows, start=2):
                is_gt = (mrow[1] == "Grand Total")
                t_f = m_tot_txt if is_gt else m_txt
                n_f = m_tot_num if is_gt else m_num
                ws_mon.write(r_i, 0, mrow[0], t_f)
                ws_mon.write(r_i, 1, mrow[1], t_f)
                for c_i in range(2, 7):
                    val = mrow[c_i]
                    if val == 0 and not is_gt and c_i >= 3:
                        ws_mon.write_blank(r_i, c_i, None, n_f)
                    else:
                        ws_mon.write_number(r_i, c_i, val, n_f)

            ws_mon.set_column(0, 0, 14)
            ws_mon.set_column(1, 1, 14)
            ws_mon.set_column(2, 6, 14)
            if log_cb:
                log_cb("Added styled 'Monthly_Summary' tab (NotDone|Site by LastCheckDate Month).")

        if log_cb:
            log_cb("Finalizing single XLSX file...")
        wb.close()
        os.replace(tmp_path, out_path)
        if log_cb:
            log_cb(f"Saved single XLSX ({total:,} rows) in {time.perf_counter() - t0:.2f}s (xlsxwriter).")
        return out_path

    wb_out = openpyxl.Workbook(write_only=True)
    ws_out = wb_out.create_sheet(title=sheet_name)
    ws_out.append([preserve_raw_value(v) for v in header])
    step = 25000
    for idx, r in enumerate(rows, start=1):
        row_vals = [
            preserve_raw_value(r[c] if c < len(r) else "", is_date_col=(c in DATE_COL_INDICES))
            for c in range(len(header))
        ]
        ws_out.append(row_vals)
        if idx % step == 0:
            if log_cb:
                log_cb(f"Appended {idx:,}/{total:,} rows ({time.perf_counter() - t0:.1f}s)...")
            if prog_cb and total > 0:
                prog_cb(prog_start + (idx / total) * (prog_end - prog_start))
    if summary_rows:
        ws_sum = wb_out.create_sheet(title="Summary")
        ws_sum.append(["", "", "Total", "", "", "Pri", "", ""])
        ws_sum.append(["Date", "SourceType", "Grand Total", "BACK", "New", "Grand Total", "BACK", "New"])
        for srow in summary_rows:
            ws_sum.append(srow)
    if monthly_summary_rows:
        ws_mon = wb_out.create_sheet(title="Monthly_Summary")
        ws_mon.append(["Date", "Flag", "Grand Total", "Backlog", "", "NewAdd", ""])
        ws_mon.append(["Date", "Month", "Total", "LC Side", "Sourcing Side", "LC Side", "Sourcing Side"])
        for mrow in monthly_summary_rows:
            ws_mon.append(mrow)
    if log_cb:
        log_cb("Compressing & saving single XLSX file...")
    wb_out.save(tmp_path)
    wb_out.close()
    os.replace(tmp_path, out_path)
    if log_cb:
        log_cb(f"Saved single XLSX ({total:,} rows) in {time.perf_counter() - t0:.2f}s (openpyxl).")
    return out_path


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
        out[i] = preserve_raw_value(prev_row[i], is_date_col=(i in DATE_COL_INDICES))
    out[FLAG_IDX] = "Back"
    return out


def build_new_row_exact(curr_row, master_row_dup):
    out = [""] * TARGET_LEN
    lc = min(len(curr_row), MASTER_START_IDX)
    for i in range(lc):
        out[i] = preserve_raw_value(curr_row[i], is_date_col=(i in DATE_COL_INDICES))
    out[FLAG_IDX] = "New"

    if master_row_dup is not None:
        max_copy = min(len(master_row_dup), TARGET_LEN - MASTER_START_IDX)
        for j in range(max_copy):
            t_idx = MASTER_START_IDX + j
            out[t_idx] = preserve_raw_value(master_row_dup[j], is_date_col=(t_idx in DATE_COL_INDICES))
        if BOOK6_ONLINE_IDX_1 < TARGET_LEN and BOOK6_ONLINE_IDX_2 < TARGET_LEN:
            if out[BOOK6_ONLINE_IDX_1] != "" and out[BOOK6_ONLINE_IDX_2] == "":
                out[BOOK6_ONLINE_IDX_2] = out[BOOK6_ONLINE_IDX_1]
            elif out[BOOK6_ONLINE_IDX_2] != "" and out[BOOK6_ONLINE_IDX_1] == "":
                out[BOOK6_ONLINE_IDX_1] = out[BOOK6_ONLINE_IDX_2]
    return out


def apply_tool_mapping_workbook(rows, tool_mapping_path, mode="fill_blanks", log_cb=None):
    """
    Applies Tool Mapping.xlsx (strict matching):
      - Sheet 'Tool Falg': strictly matches LatestCompany -> writes Tool_Flag to Column P (Tool, idx 15).
      - Sheet 'Mapping': strictly matches ZCompanyName -> writes Mapping to Column R (idx 17) & Module Name to Column S (idx 18).
    """
    if not tool_mapping_path:
        return rows
    t0 = time.perf_counter()

    # 1. Tool Falg sheet
    tool_map = {}
    try:
        t_rows = read_sheet_rows_fast(tool_mapping_path, sheet_name="Tool Falg", log_cb=log_cb, label="Tool Falg")
        if t_rows:
            th = [str(h).strip() if h is not None else "" for h in t_rows[0]]
            key_idx = th.index("LatestCompany") if "LatestCompany" in th else 0
            val_idx = th.index("Tool_Flag") if "Tool_Flag" in th else 1
            for r in t_rows[1:]:
                if not r or key_idx >= len(r) or val_idx >= len(r):
                    continue
                k = _norm_company_key(r[key_idx])
                v = preserve_raw_value(r[val_idx])
                if k and v != "" and k not in tool_map:
                    tool_map[k] = v
    except Exception as e:
        if log_cb:
            log_cb(f"Tool Falg warning: {e}")

    # 2. Mapping sheet
    map_dict = {}
    try:
        m_rows = read_sheet_rows_fast(tool_mapping_path, sheet_name="Mapping", log_cb=log_cb, label="Mapping")
        if m_rows:
            mh = [str(h).strip() if h is not None else "" for h in m_rows[0]]
            key_idx = mh.index("ZCompanyName") if "ZCompanyName" in mh else 0
            mp_idx = mh.index("Mapping") if "Mapping" in mh else 1
            mod_idx = mh.index("Module Name") if "Module Name" in mh else 2
            for r in m_rows[1:]:
                if not r or key_idx >= len(r):
                    continue
                k = _norm_company_key(r[key_idx])
                mp_v = preserve_raw_value(r[mp_idx]) if mp_idx < len(r) else ""
                mod_v = preserve_raw_value(r[mod_idx]) if mod_idx < len(r) else ""
                if k and k not in map_dict:
                    map_dict[k] = (mp_v, mod_v)
    except Exception as e:
        if log_cb:
            log_cb(f"Mapping sheet warning: {e}")

    tool_hits = 0
    map_hits = 0
    for r in rows:
        latest_k = _norm_company_key(r[LATEST_COMP_IDX] if LATEST_COMP_IDX < len(r) else "")
        zcomp_k = _norm_company_key(r[ZCOMP_COL_IDX] if ZCOMP_COL_IDX < len(r) else "")

        t_val = tool_map.get(latest_k)
        if t_val is not None and t_val != "":
            if mode == "overwrite" or r[TOOL_COL_IDX] == "":
                if r[TOOL_COL_IDX] != t_val:
                    r[TOOL_COL_IDX] = t_val
                    tool_hits += 1

        m_entry = map_dict.get(zcomp_k)
        if m_entry is not None:
            mp_v, mod_v = m_entry
            updated = False
            if mp_v != "" and (mode == "overwrite" or r[MAPPING_COL_IDX] == ""):
                r[MAPPING_COL_IDX] = mp_v
                updated = True
            if mod_v != "" and (mode == "overwrite" or r[MODULE_COL_IDX] == ""):
                r[MODULE_COL_IDX] = mod_v
                updated = True
            if updated:
                map_hits += 1

    if log_cb:
        log_cb(
            f"Tool Mapping applied ({mode}): Tool(P) updated={tool_hits:,}, "
            f"Mapping/Module(R,S) updated={map_hits:,} in {time.perf_counter() - t0:.2f}s."
        )
    return rows






def compute_summary_rows(rows, report_date=None):
    """
    Computes pivot-like Summary sheet from final Book6 rows:
    Groups SourceType (col AJ) into: Datasheet, Website, Part List, Others.
    Splits counts into Total (Grand Total / BACK / New) and Pri (Pri non-empty / ==1 / Truthy).
    """
    if report_date is None:
        report_date = datetime.date.today().strftime("%m/%d/%Y")

    buckets = ["Datasheet", "Website", "Part List", "Others"]
    stats = {
        b: {"t_back": 0, "t_new": 0, "p_back": 0, "p_new": 0}
        for b in buckets
    }

    excluded_done = 0
    for r in rows:
        # Exclude rows where Status (col O, idx 14) is Done from Summary
        status_cf = str(r[STATUS_COL_IDX]).strip().casefold() if len(r) > STATUS_COL_IDX and r[STATUS_COL_IDX] is not None else ""
        if status_cf == "done":
            excluded_done += 1
            continue

        # SourceType bucket (col AJ, idx 35)
        st_raw = str(r[SOURCE_TYPE_IDX]).strip() if len(r) > SOURCE_TYPE_IDX and r[SOURCE_TYPE_IDX] is not None else ""
        st_cf = st_raw.casefold()
        if st_cf == "datasheet":
            b = "Datasheet"
        elif st_cf == "website":
            b = "Website"
        elif st_cf == "part list":
            b = "Part List"
        else:
            b = "Others"

        # Flag (col J, idx 9)
        flag_cf = str(r[FLAG_IDX]).strip().casefold() if len(r) > FLAG_IDX and r[FLAG_IDX] is not None else ""
        is_back = (flag_cf == "back")
        is_new = (flag_cf == "new")

        # Pri (col H, idx 7): considered Pri when non-empty and not 0 / false / no
        pri_raw = r[PRI_COL_IDX] if len(r) > PRI_COL_IDX else ""
        if isinstance(pri_raw, bool):
            is_pri = pri_raw
        elif isinstance(pri_raw, (int, float)):
            is_pri = (pri_raw != 0)
        else:
            p_str = str(pri_raw).strip().casefold() if pri_raw is not None else ""
            is_pri = p_str not in ("", "0", "0.0", "false", "no", "none", "nan")

        if is_back:
            stats[b]["t_back"] += 1
            if is_pri:
                stats[b]["p_back"] += 1
        elif is_new:
            stats[b]["t_new"] += 1
            if is_pri:
                stats[b]["p_new"] += 1
        else:
            # Count towards total if neither explicit BACK nor New
            pass

    summary_rows = []
    gt_tb = gt_tn = gt_pb = gt_pn = 0
    for b in buckets:
        s = stats[b]
        t_tot = s["t_back"] + s["t_new"]
        p_tot = s["p_back"] + s["p_new"]
        summary_rows.append([report_date, b, t_tot, s["t_back"], s["t_new"], p_tot, s["p_back"], s["p_new"]])
        gt_tb += s["t_back"]
        gt_tn += s["t_new"]
        gt_pb += s["p_back"]
        gt_pn += s["p_new"]

    summary_rows.append([
        report_date,
        "Grand Total",
        gt_tb + gt_tn,
        gt_tb,
        gt_tn,
        gt_pb + gt_pn,
        gt_pb,
        gt_pn,
    ])
    return summary_rows, excluded_done


_MONTH_NAMES = [
    "", "Jan", "Feb", "Mar", "Apr", "May", "Jun",
    "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
]
_MONTH_LOOKUP = {
    "jan": 1, "january": 1, "1": 1, "01": 1,
    "feb": 2, "february": 2, "2": 2, "02": 2,
    "mar": 3, "march": 3, "3": 3, "03": 3,
    "apr": 4, "april": 4, "4": 4, "04": 4,
    "may": 5, "5": 5, "05": 5,
    "jun": 6, "june": 6, "6": 6, "06": 6,
    "jul": 7, "july": 7, "7": 7, "07": 7,
    "aug": 8, "august": 8, "8": 8, "08": 8,
    "sep": 9, "sept": 9, "september": 9, "9": 9, "09": 9,
    "oct": 10, "october": 10, "10": 10,
    "nov": 11, "november": 11, "11": 11,
    "dec": 12, "december": 12, "12": 12,
}


def _parse_ym_token(token):
    """
    Parses a single year-month or date token into (year, month, day_or_none).
    Supports: YYYY-MM, YYYY/MM, YYYY-MM-DD, MM/YYYY, Mon YYYY, Month YYYY.
    """
    if not token:
        return None
    t = str(token).strip()
    # YYYY-MM-DD or YYYY/MM/DD
    m = re.match(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$", t)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            return (y, mo, d)
    # YYYY-MM or YYYY/MM
    m = re.match(r"^(\d{4})[-/](\d{1,2})$", t)
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
        if 1 <= mo <= 12:
            return (y, mo, None)
    # MM/YYYY or MM-YYYY
    m = re.match(r"^(\d{1,2})[-/](\d{4})$", t)
    if m:
        mo, y = int(m.group(1)), int(m.group(2))
        if 1 <= mo <= 12:
            return (y, mo, None)
    # Mon YYYY or Month YYYY
    m = re.match(r"^([A-Za-z]+)\s+(\d{4})$", t)
    if m:
        mo = _MONTH_LOOKUP.get(m.group(1).casefold())
        y = int(m.group(2))
        if mo:
            return (y, mo, None)
    return None


def parse_date_month_range(range_from="", range_to="", legacy_spec=""):
    """
    Returns a dict describing the filter:
      - kind: "none" | "ym_range" | "date_range" | "legacy_months"
      - start: (y, m) or datetime.date
      - end:   (y, m) or datetime.date
      - months: set of ints (for legacy_months only)
    """
    rf = (range_from or "").strip()
    rt = (range_to or "").strip()
    leg = (legacy_spec or "").strip()

    if not rf and not rt and leg:
        # Check if legacy_spec itself contains a year-month range like "2025-10 to 2026-12" or "2025-10..2026-12"
        parts = re.split(r"\s*(?:to|\.\.|~)\s*", leg, maxsplit=1, flags=re.IGNORECASE)
        if len(parts) == 2 and (_parse_ym_token(parts[0]) or _parse_ym_token(parts[1])):
            rf, rt = parts[0], parts[1]
        else:
            months = parse_selected_months(leg)
            if months:
                return {"kind": "legacy_months", "months": months}
            return {"kind": "none"}

    if not rf and not rt:
        return {"kind": "none"}

    tok_a = _parse_ym_token(rf) if rf else None
    tok_b = _parse_ym_token(rt) if rt else None

    has_day = (tok_a and tok_a[2] is not None) or (tok_b and tok_b[2] is not None)
    if has_day:
        start_dt = (
            datetime.date(tok_a[0], tok_a[1], tok_a[2])
            if tok_a and tok_a[2] is not None
            else (datetime.date(tok_a[0], tok_a[1], 1) if tok_a else datetime.date.min)
        )
        if tok_b and tok_b[2] is not None:
            end_dt = datetime.date(tok_b[0], tok_b[1], tok_b[2])
        elif tok_b:
            # End of month
            if tok_b[1] == 12:
                end_dt = datetime.date(tok_b[0], 12, 31)
            else:
                end_dt = datetime.date(tok_b[0], tok_b[1] + 1, 1) - datetime.timedelta(days=1)
        else:
            end_dt = datetime.date.max
        if start_dt > end_dt:
            start_dt, end_dt = end_dt, start_dt
        return {"kind": "date_range", "start": start_dt, "end": end_dt}

    start_ym = (tok_a[0], tok_a[1]) if tok_a else (0, 0)
    end_ym = (tok_b[0], tok_b[1]) if tok_b else (9999, 12)
    if start_ym > end_ym:
        start_ym, end_ym = end_ym, start_ym
    return {"kind": "ym_range", "start": start_ym, "end": end_ym}


def parse_selected_months(spec):
    """
    Legacy helper for month-only strings like '5,6,7,8,9,10,11,12', 'May-Dec', or 'May, Jun, Nov'.
    """
    if not spec or not str(spec).strip():
        return None
    selected = set()
    parts = re.split(r"[,;\s]+", str(spec).strip())
    for p in parts:
        if not p:
            continue
        if "-" in p:
            bounds = p.split("-", 1)
            a = _MONTH_LOOKUP.get(bounds[0].strip().casefold())
            b = _MONTH_LOOKUP.get(bounds[1].strip().casefold())
            if a and b:
                if a <= b:
                    selected.update(range(a, b + 1))
                else:
                    selected.update(range(a, 13))
                    selected.update(range(1, b + 1))
        else:
            m = _MONTH_LOOKUP.get(p.strip().casefold())
            if m:
                selected.add(m)
    return selected if selected else None


def compute_monthly_side_summary(
    rows,
    report_date=None,
    selected_months_spec="",
    range_from="",
    range_to="",
):
    """
    Builds Monthly_Summary rows strictly for Status (Col O, idx 14) == 'NotDone|Site',
    grouped by Year-Month of LastCheckDate (Col AP, idx 41) so different years never collide:
      - Backlog: Flag == 'Back' split into LC Side / Sourcing Side
      - NewAdd:  Flag == 'New'  split into LC Side / Sourcing Side
    Returns (monthly_rows, matched_count, skipped_no_date, range_label).
    """
    if report_date is None:
        report_date = datetime.date.today().strftime("%m/%d/%Y")

    rng = parse_date_month_range(range_from=range_from, range_to=range_to, legacy_spec=selected_months_spec)
    kind = rng["kind"]

    buckets = {}
    matched = 0
    skipped_no_date = 0

    for r in rows:
        status_cf = (
            str(r[STATUS_COL_IDX]).strip().casefold()
            if len(r) > STATUS_COL_IDX and r[STATUS_COL_IDX] is not None
            else ""
        )
        if status_cf != "notdone|site":
            continue

        lc_dt = parse_date_value(r[LAST_CHECK_IDX]) if len(r) > LAST_CHECK_IDX else None
        if lc_dt is None:
            skipped_no_date += 1
            continue

        d_only = lc_dt.date()
        ym = (d_only.year, d_only.month)

        if kind == "date_range":
            if not (rng["start"] <= d_only <= rng["end"]):
                continue
        elif kind == "ym_range":
            if not (rng["start"] <= ym <= rng["end"]):
                continue
        elif kind == "legacy_months":
            if d_only.month not in rng["months"]:
                continue

        flag_cf = (
            str(r[FLAG_IDX]).strip().casefold()
            if len(r) > FLAG_IDX and r[FLAG_IDX] is not None
            else ""
        )
        side_cf = (
            str(r[SIDE_COL_IDX]).strip().casefold()
            if len(r) > SIDE_COL_IDX and r[SIDE_COL_IDX] is not None
            else ""
        )
        is_lc = side_cf.startswith("lc")
        is_src = side_cf.startswith("src")

        if flag_cf == "back":
            b = buckets.setdefault(ym, {"b_lc": 0, "b_src": 0, "n_lc": 0, "n_src": 0})
            if is_lc:
                b["b_lc"] += 1
            elif is_src:
                b["b_src"] += 1
            matched += 1
        elif flag_cf == "new":
            b = buckets.setdefault(ym, {"b_lc": 0, "b_src": 0, "n_lc": 0, "n_src": 0})
            if is_lc:
                b["n_lc"] += 1
            elif is_src:
                b["n_src"] += 1
            matched += 1

    ordered_yms = sorted(buckets.keys())
    monthly_rows = []
    gt_b_lc = gt_b_src = gt_n_lc = gt_n_src = 0
    for y, m in ordered_yms:
        s = buckets[(y, m)]
        row_tot = s["b_lc"] + s["b_src"] + s["n_lc"] + s["n_src"]
        label_ym = f"{y}-{_MONTH_NAMES[m]}"
        monthly_rows.append([
            report_date,
            label_ym,
            row_tot,
            s["b_lc"],
            s["b_src"],
            s["n_lc"],
            s["n_src"],
        ])
        gt_b_lc += s["b_lc"]
        gt_b_src += s["b_src"]
        gt_n_lc += s["n_lc"]
        gt_n_src += s["n_src"]

    monthly_rows.append([
        report_date,
        "Grand Total",
        gt_b_lc + gt_b_src + gt_n_lc + gt_n_src,
        gt_b_lc,
        gt_b_src,
        gt_n_lc,
        gt_n_src,
    ])

    if kind == "date_range":
        range_label = f"{rng['start']} .. {rng['end']}"
    elif kind == "ym_range":
        sa = f"{rng['start'][0]:04d}-{rng['start'][1]:02d}" if rng["start"][0] > 0 else "START"
        sb = f"{rng['end'][0]:04d}-{rng['end'][1]:02d}" if rng["end"][0] < 9999 else "END"
        range_label = f"{sa} .. {sb}"
    elif kind == "legacy_months":
        range_label = f"LEGACY_MONTHS({selected_months_spec})"
    else:
        range_label = "ALL"

    return monthly_rows, matched, skipped_no_date, range_label


def _sanitize_sheet_name(name, fallback="Sheet1"):
    cleaned = re.sub(r"[\/*?:\[\]]", "_", str(name or fallback)).strip()
    return (cleaned or fallback)[:31]


def build_split_datasets(rows):
    """
    Filters final Book6 rows into three operational datasets using today's date:
      1. ds_pl_not_done: SourceType (AJ) in {'datasheet', 'part list'} and Status (O) != 'done'
      2. need_run:       Status (O) == 'notdone|site' and Tool (P) == 'tool'
      3. cs_run:         Status (O) == 'notdone|site' and Side (Q) starts with 'src'
    Returns (datasets_dict, counts_dict, date_tokens_dict).
    """
    today = datetime.date.today()
    dmy = today.strftime("%d-%m-%Y")
    dd_mmm = today.strftime("%d_%b").upper()

    ds_pl_rows = []
    need_run_rows = []
    cs_run_rows = []

    for r in rows:
        status_cf = (
            str(r[STATUS_COL_IDX]).strip().casefold()
            if len(r) > STATUS_COL_IDX and r[STATUS_COL_IDX] is not None
            else ""
        )
        st_cf = (
            str(r[SOURCE_TYPE_IDX]).strip().casefold()
            if len(r) > SOURCE_TYPE_IDX and r[SOURCE_TYPE_IDX] is not None
            else ""
        )
        tool_cf = (
            str(r[TOOL_COL_IDX]).strip().casefold()
            if len(r) > TOOL_COL_IDX and r[TOOL_COL_IDX] is not None
            else ""
        )
        side_cf = (
            str(r[SIDE_COL_IDX]).strip().casefold()
            if len(r) > SIDE_COL_IDX and r[SIDE_COL_IDX] is not None
            else ""
        )

        if st_cf in ("datasheet", "part list") and status_cf != "done":
            ds_pl_rows.append(r)

        if status_cf == "notdone|site":
            if tool_cf == "tool":
                need_run_rows.append(r)
            if side_cf.startswith("src"):
                cs_run_rows.append(r)

    datasets = {
        "ds_pl": (f"DS&PL Not Done {dmy}.xlsx", _sanitize_sheet_name(f"DS_PL_NotDone_{dmy}"), ds_pl_rows),
        "need_run": (f"Need Run {dmy}.xlsx", _sanitize_sheet_name(f"Need_Run_{dmy}"), need_run_rows),
        "cs_run": (f"CS_Run_{dd_mmm}.xlsx", _sanitize_sheet_name(f"CS_Run_{dd_mmm}"), cs_run_rows),
    }
    counts = {
        "ds_pl": len(ds_pl_rows),
        "need_run": len(need_run_rows),
        "cs_run": len(cs_run_rows),
    }
    return datasets, counts, {"dmy": dmy, "dd_mmm": dd_mmm}


def export_split_reports(
    out_xlsx_path,
    header,
    rows,
    mode="separate_files",
    engine="xlsxwriter",
    log_cb=None,
    write_manifest=True,
):
    """
    Exports the 3 operational datasets either as 3 separate .xlsx files (default)
    or as 3 sheets inside a single companion workbook.
    """
    datasets, counts, _ = build_split_datasets(rows)
    out_dir = os.path.dirname(os.path.abspath(out_xlsx_path))
    os.makedirs(out_dir, exist_ok=True)
    created_files = []

    if mode == "sheets_in_workbook":
        base_no_ext = os.path.splitext(out_xlsx_path)[0]
        companion_path = f"{base_no_ext}_Operational_Splits.xlsx"
        tmp_path = companion_path + ".tmp.xlsx"
        if engine == "xlsxwriter" and HAS_XLSXWRITER:
            wb = xlsxwriter.Workbook(
                tmp_path,
                {
                    "constant_memory": False,
                    "strings_to_formulas": False,
                    "strings_to_urls": False,
                    "nan_inf_to_errors": False,
                    "default_date_format": "yyyy-mm-dd",
                },
            )
            date_fmt = wb.add_format({"num_format": "yyyy-mm-dd"})
            for key in ("ds_pl", "need_run", "cs_run"):
                _, sh_name, s_rows = datasets[key]
                ws = wb.add_worksheet(sh_name)
                ws.write_row(0, 0, [preserve_raw_value(v) for v in header])
                for idx, r in enumerate(s_rows, start=1):
                    row_vals = [
                        preserve_raw_value(r[c] if c < len(r) else "", is_date_col=(c in DATE_COL_INDICES))
                        for c in range(len(header))
                    ]
                    ws.write_row(idx, 0, row_vals)
                    for c_idx in DATE_COL_INDICES:
                        if c_idx < len(row_vals) and isinstance(row_vals[c_idx], datetime.datetime):
                            ws.write_datetime(idx, c_idx, row_vals[c_idx], date_fmt)
            wb.close()
            os.replace(tmp_path, companion_path)
        else:
            wb_out = openpyxl.Workbook(write_only=True)
            for key in ("ds_pl", "need_run", "cs_run"):
                _, sh_name, s_rows = datasets[key]
                ws = wb_out.create_sheet(title=sh_name)
                ws.append([preserve_raw_value(v) for v in header])
                for r in s_rows:
                    row_vals = [
                        preserve_raw_value(r[c] if c < len(r) else "", is_date_col=(c in DATE_COL_INDICES))
                        for c in range(len(header))
                    ]
                    ws.append(row_vals)
            wb_out.save(tmp_path)
            wb_out.close()
            os.replace(tmp_path, companion_path)
        created_files.append(companion_path)
        if log_cb:
            log_cb(
                f"Split workbook saved: {os.path.basename(companion_path)} "
                f"(DS&PL={counts['ds_pl']:,}, NeedRun={counts['need_run']:,}, CS_Run={counts['cs_run']:,})."
            )
    else:
        for key in ("ds_pl", "need_run", "cs_run"):
            fname, sh_name, s_rows = datasets[key]
            fpath = os.path.join(out_dir, fname)
            write_xlsx_single_atomic(
                fpath,
                header,
                s_rows,
                sheet_name=sh_name,
                log_cb=None,
                prog_cb=None,
                engine=engine,
            )
            created_files.append(fpath)
            if log_cb:
                log_cb(f"Split file saved: {fname} ({len(s_rows):,} rows).")

    if write_manifest:
        manifest_path = os.path.splitext(out_xlsx_path)[0] + "_Split_Manifest.txt"
        lines = [
            f"Generated At: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
            f"Source Workbook: {os.path.abspath(out_xlsx_path)}",
            f"Export Mode: {mode}",
            f"DS&PL Not Done rows: {counts['ds_pl']:,}",
            f"Need Run rows: {counts['need_run']:,}",
            f"CS_Run rows: {counts['cs_run']:,}",
            "Files:",
        ] + [f"  - {p}" for p in created_files]
        with open(manifest_path, "w", encoding="utf-8") as f:
            f.write("\n".join(lines) + "\n")
        if log_cb:
            log_cb(f"Split manifest saved: {os.path.basename(manifest_path)}.")

    return created_files, counts




def apply_sourcing_status_workbook(rows, sourcing_path, mode="replace_all", log_cb=None):
    """
    1. Moves Columns V & W (Final Status / Comment) into Columns T & U (idx 19, 20).
    2. Reads first sheet of Sourcing Status workbook (like CS_Run_13_DEC.xlsx),
       matches by PartID, and replaces V & W (idx 21, 22) unconditionally
       (replace_all: if PartID missing or blank in file, clears V & W).
    """
    if not rows:
        return rows

    # Step 1: Shift V, W -> T, U
    shifted = 0
    for r in rows:
        if len(r) <= FINAL_COMMENT_2_IDX:
            continue
        v_val = r[FINAL_STATUS_2_IDX]
        w_val = r[FINAL_COMMENT_2_IDX]
        if v_val != "" or w_val != "":
            r[FINAL_STATUS_1_IDX] = v_val
            r[FINAL_COMMENT_1_IDX] = w_val
            shifted += 1
    if log_cb:
        log_cb(f"Shifted V,W -> T,U on {shifted:,} rows.")

    if not sourcing_path:
        cleared = 0
        for r in rows:
            if len(r) <= FINAL_COMMENT_2_IDX:
                continue
            if r[FINAL_STATUS_2_IDX] != "" or r[FINAL_COMMENT_2_IDX] != "":
                r[FINAL_STATUS_2_IDX] = ""
                r[FINAL_COMMENT_2_IDX] = ""
                cleared += 1
        if log_cb:
            log_cb(f"Sourcing Status (replace_all, no file): cleared V,W on {cleared:,} rows.")
        return rows

    t0 = time.perf_counter()
    s_rows = read_sheet_rows_fast(sourcing_path, sheet_name=None, log_cb=log_cb, label="Sourcing Status")
    if not s_rows:
        return rows

    s_header = [str(h).strip() if h is not None else "" for h in s_rows[0]]
    pid_idx = 0
    for idx, h in enumerate(s_header):
        if h.lower() == "partid":
            pid_idx = idx
            break

    ncols = len(s_header)
    if ncols < 2:
        if log_cb:
            log_cb("Sourcing Status warning: fewer than 2 columns found.")
        return rows
    val_col_1 = ncols - 2
    val_col_2 = ncols - 1

    s_map = {}
    for r in s_rows[1:]:
        if not r or pid_idx >= len(r):
            continue
        k = norm_key(r[pid_idx])
        if k and k not in s_map:
            c1 = preserve_raw_value(r[val_col_1]) if val_col_1 < len(r) else ""
            c2 = preserve_raw_value(r[val_col_2]) if val_col_2 < len(r) else ""
            s_map[k] = (c1, c2)
    del s_rows

    pid_col_book6 = 5  # Column F (PartID)
    hits = 0
    cleared_missing = 0
    for r in rows:
        if len(r) <= FINAL_COMMENT_2_IDX:
            continue
        pid = norm_key(r[pid_col_book6] if pid_col_book6 < len(r) else "")
        entry = s_map.get(pid)
        if entry is None:
            if r[FINAL_STATUS_2_IDX] != "" or r[FINAL_COMMENT_2_IDX] != "":
                r[FINAL_STATUS_2_IDX] = ""
                r[FINAL_COMMENT_2_IDX] = ""
                cleared_missing += 1
            continue
        c1, c2 = entry
        if r[FINAL_STATUS_2_IDX] != c1 or r[FINAL_COMMENT_2_IDX] != c2:
            r[FINAL_STATUS_2_IDX] = c1
            r[FINAL_COMMENT_2_IDX] = c2
            hits += 1

    if log_cb:
        log_cb(
            f"Sourcing Status applied (replace_all) from cols '{s_header[val_col_1]}', '{s_header[val_col_2]}' -> V,W: "
            f"updated={hits:,}, cleared_missing={cleared_missing:,} in {time.perf_counter() - t0:.2f}s."
        )
    return rows


def apply_side_from_final_status(rows, log_cb=None):
    """
    Step A (before Final Status mapping):
      - If ZLC (Col AD, idx 29) == 'Obsolete' -> Side (Col Q, idx 16) = 'Obs'
    Step B (for remaining rows):
      - Maps Final Status (Col V, idx 21) -> Side (Col Q, idx 16) using today's date (DDMM):
        * Mapped 'LC' -> 'LC<DDMM>'
        * Mapped contains 'Sourcing' -> 'SRC<DDMM>'
      - If Final Status (Col V) is empty:
        * If existing Side (Col Q) starts with 'SRC' (case-insensitive) -> 'SRC<DDMM>'
        * If existing Side (Col Q) starts with 'LC' (case-insensitive) -> 'LC<DDMM>'
    Step C (fallback for rows where Side / Col Q is still empty):
      - If Module Name (Col S, idx 18) is empty, '0', or '#N/A' -> 'LC<DDMM>'
      - Else if Mapping (Col R, idx 17) contains 'Website (No config)' or 'Website (Manual)' -> 'LC<DDMM>'
      - Else if Mapping (Col R, idx 17) is non-empty -> 'SRC<DDMM>'
      - Otherwise leave Column Q as is
    """
    t0 = time.perf_counter()
    ddmm = datetime.date.today().strftime("%d%m")
    lc_val = f"LC{ddmm}"
    src_val = f"SRC{ddmm}"

    status_side_map = {
        "found": "LC",
        "erorr & output pattern": "Sourcing & LC",
        "error & output pattern": "Sourcing & LC",
        "in progress": "Sourcing",
        "failed block": "Sourcing",
        "broken & notfound": "LC",
        "failed many times": "Sourcing & LC",
        "don't meet configuration": "LC",
        "wrong module name": "Sourcing",
        "need module name": "Sourcing",
        "wrong file type": "Sourcing",
        "need file type": "Sourcing",
        "pdf": "LC",
    }

    lc_mapping_markers = ("website (no config)", "website (manual)")
    empty_module_markers = {"", "0", "0.0", "#n/a", "n/a", "na", "none", "null", "nan"}

    obs_count = 0
    lc_count = 0
    src_count = 0
    fb_lc_count = 0
    fb_src_count = 0
    unchanged = 0

    max_needed_idx = max(FINAL_STATUS_2_IDX, ZLC_COL_IDX, SIDE_COL_IDX, MAPPING_COL_IDX, MODULE_COL_IDX)

    for r in rows:
        if len(r) <= max_needed_idx:
            unchanged += 1
            continue

        # Step A: ZLC == Obsolete -> Side = Obs
        zlc_cf = str(r[ZLC_COL_IDX]).strip().casefold() if r[ZLC_COL_IDX] is not None else ""
        if zlc_cf == "obsolete":
            r[SIDE_COL_IDX] = "Obs"
            obs_count += 1
            continue

        handled = False
        fs_raw = str(r[FINAL_STATUS_2_IDX]).strip() if r[FINAL_STATUS_2_IDX] is not None else ""
        if fs_raw:
            side_label = status_side_map.get(fs_raw.casefold())
            if side_label:
                if "sourcing" in side_label.casefold():
                    r[SIDE_COL_IDX] = src_val
                    src_count += 1
                    handled = True
                elif side_label.casefold() == "lc":
                    r[SIDE_COL_IDX] = lc_val
                    lc_count += 1
                    handled = True

        if not handled:
            cur_side_raw = r[SIDE_COL_IDX]
            cur_side = str(cur_side_raw).strip().casefold() if cur_side_raw is not None else ""
            if cur_side.startswith("src"):
                r[SIDE_COL_IDX] = src_val
                src_count += 1
                handled = True
            elif cur_side.startswith("lc"):
                r[SIDE_COL_IDX] = lc_val
                lc_count += 1
                handled = True

        if handled:
            continue

        # Step C: Fallback for rows where Side (Col Q) is still empty
        side_still_empty = (r[SIDE_COL_IDX] is None) or (str(r[SIDE_COL_IDX]).strip() == "")
        if not side_still_empty:
            unchanged += 1
            continue

        mod_cf = str(r[MODULE_COL_IDX]).strip().casefold() if r[MODULE_COL_IDX] is not None else ""
        map_raw = str(r[MAPPING_COL_IDX]).strip() if r[MAPPING_COL_IDX] is not None else ""
        map_cf = map_raw.casefold()

        if mod_cf in empty_module_markers:
            r[SIDE_COL_IDX] = lc_val
            fb_lc_count += 1
        elif any(marker in map_cf for marker in lc_mapping_markers):
            r[SIDE_COL_IDX] = lc_val
            fb_lc_count += 1
        elif map_raw != "":
            r[SIDE_COL_IDX] = src_val
            fb_src_count += 1
        else:
            unchanged += 1

    if log_cb:
        log_cb(
            f"Side rules applied (Col Q) in {time.perf_counter() - t0:.2f}s: "
            f"Obs={obs_count:,}, {lc_val}={lc_count:,}, {src_val}={src_count:,}, "
            f"FallbackLC={fb_lc_count:,}, FallbackSRC={fb_src_count:,}, Unchanged={unchanged:,}."
        )
    return rows



def apply_status_rules(rows, log_cb=None):
    """
    Applies Status classification rule to ALL rows (New & Back) -> Column O (idx 14):
      1. If 0 <= (Today - LastCheckDate).days <= 14 -> "Done"
      2. Else if ZLC (col AD) == "Obsolete" -> "Obs"
      3. Else inspect SourceType (col AJ):
         - Contact, PCN, PDN -> "OutScope"
         - Datasheet, Other Document, Part List, Direct Feed -> "NotDone|Other"
         - Website -> "NotDone|Site"
         - Empty / other -> leave Column O as is
    """
    t0 = time.perf_counter()
    today = datetime.date.today()

    outscope_types = {"contact", "pcn", "pdn"}
    other_types = {"datasheet", "other document", "part list", "direct feed"}

    counts = {
        "Done": 0,
        "Obs": 0,
        "OutScope": 0,
        "NotDone|Other": 0,
        "NotDone|Site": 0,
        "Unchanged": 0,
    }

    for r in rows:
        if len(r) <= LAST_CHECK_IDX:
            counts["Unchanged"] += 1
            continue

        # 1. Check LastCheckDate (col AP)
        lc_dt = parse_date_value(r[LAST_CHECK_IDX])
        if lc_dt is not None:
            diff_days = (today - lc_dt.date()).days
            if 0 <= diff_days <= 14:
                r[STATUS_COL_IDX] = "Done"
                counts["Done"] += 1
                continue

        # 2. Check ZLC (col AD)
        zlc_val = str(r[ZLC_COL_IDX]).strip().casefold() if r[ZLC_COL_IDX] is not None else ""
        if zlc_val == "obsolete":
            r[STATUS_COL_IDX] = "Obs"
            counts["Obs"] += 1
            continue

        # 3. Check SourceType (col AJ)
        st_val = str(r[SOURCE_TYPE_IDX]).strip().casefold() if r[SOURCE_TYPE_IDX] is not None else ""
        if not st_val:
            counts["Unchanged"] += 1
            continue
        if st_val in outscope_types:
            r[STATUS_COL_IDX] = "OutScope"
            counts["OutScope"] += 1
        elif st_val in other_types:
            r[STATUS_COL_IDX] = "NotDone|Other"
            counts["NotDone|Other"] += 1
        elif st_val == "website":
            r[STATUS_COL_IDX] = "NotDone|Site"
            counts["NotDone|Site"] += 1
        else:
            counts["Unchanged"] += 1

    if log_cb:
        log_cb(
            f"Status rules applied (Col O) in {time.perf_counter() - t0:.2f}s: "
            f"Done={counts['Done']:,}, Obs={counts['Obs']:,}, OutScope={counts['OutScope']:,}, "
            f"NotDone|Other={counts['NotDone|Other']:,}, NotDone|Site={counts['NotDone|Site']:,}, "
            f"Unchanged={counts['Unchanged']:,}."
        )
    return rows


def apply_extra_lookups(header, rows, extra_specs, log_cb=None):
    if not extra_specs:
        return rows

    ordered = sorted(extra_specs, key=lambda x: x.get("priority", 1))
    header_norm = [str(h).strip() for h in header]
    col_indices_by_name = {}
    for idx, name in enumerate(header_norm):
        col_indices_by_name.setdefault(name, []).append(idx)

    pid_col_primary = header_norm.index("PartID") if "PartID" in header_norm else 5
    row_lookup = {}
    for r_idx, r in enumerate(rows):
        pid = norm_key(r[pid_col_primary] if pid_col_primary < len(r) else "")
        if pid and pid not in row_lookup:
            row_lookup[pid] = r_idx

    for spec in ordered:
        path = spec["path"]
        key_col = spec.get("key_col", "PartID").strip() or "PartID"
        mode = spec.get("mode", "fill_blanks")
        t0 = time.perf_counter()

        ext_rows = read_sheet_rows_fast(path, log_cb=log_cb, label=f"Extra({os.path.basename(path)})")
        if not ext_rows:
            continue
        ext_header = [str(h).strip() if h is not None else "" for h in ext_rows[0]]
        if key_col not in ext_header:
            if log_cb:
                log_cb(f"Extra skipped ({os.path.basename(path)}): key '{key_col}' not found.")
            continue
        ext_key_idx = ext_header.index(key_col)

        ext_map = {}
        for r in ext_rows[1:]:
            if not r or ext_key_idx >= len(r):
                continue
            k = norm_key(r[ext_key_idx])
            if k and k not in ext_map:
                ext_map[k] = r
        del ext_rows

        mappings = []
        for e_idx, e_name in enumerate(ext_header):
            if e_idx == ext_key_idx or not e_name:
                continue
            if e_name in col_indices_by_name:
                for t_idx in col_indices_by_name[e_name]:
                    mappings.append((e_idx, t_idx))

        applied_cells = 0
        matched_rows = 0
        for pid, r_idx in row_lookup.items():
            ext_r = ext_map.get(pid)
            if ext_r is None:
                continue
            matched_rows += 1
            target_r = rows[r_idx]
            for e_idx, t_idx in mappings:
                if e_idx >= len(ext_r):
                    continue
                val = preserve_raw_value(ext_r[e_idx], is_date_col=(t_idx in DATE_COL_INDICES))
                if val == "":
                    continue
                if mode == "overwrite" or target_r[t_idx] == "":
                    if target_r[t_idx] != val:
                        target_r[t_idx] = val
                        applied_cells += 1

        if log_cb:
            log_cb(
                f"Extra applied ({os.path.basename(path)} | {mode}): "
                f"{matched_rows:,} rows matched, {applied_cells:,} cells updated in {time.perf_counter() - t0:.2f}s."
            )
    return rows


def run_extract_new(prev_path, curr_path, new_out_path, log_cb, prog_cb, done_cb):
    t_all = time.perf_counter()
    try:
        prev_rows = read_sheet_rows_fast(prev_path, log_cb=log_cb, label="Last Week")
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
        prog_cb(30)

        curr_rows = read_sheet_rows_fast(curr_path, log_cb=log_cb, label="Current Week")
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
        back_count = 0

        for r in curr_data:
            if not r:
                continue
            pid = norm_key(r[curr_pid_idx]) if curr_pid_idx < len(r) else ""
            if pid and pid in prev_pids:
                back_count += 1
            else:
                new_rows.append(r)
                if pid and pid not in seen_new_pids:
                    seen_new_pids.add(pid)
                    new_pids.append(pid)

        prog_cb(75)
        ext = os.path.splitext(new_out_path)[1].lower()
        if ext == ".parquet" and HAS_PYARROW:
            write_parquet_rows(new_out_path, curr_header, new_rows, log_cb=log_cb)
        elif ext == ".txt":
            write_txt_rows(new_out_path, curr_header, new_rows, log_cb=log_cb)
        else:
            write_xlsx_single_atomic(new_out_path, curr_header, new_rows, sheet_name="New_Rows", log_cb=log_cb, prog_cb=prog_cb, prog_start=75, prog_end=98)

        ids_path = os.path.splitext(new_out_path)[0] + "_PartIDs.txt"
        with open(ids_path, "w", encoding="utf-8") as f:
            f.write("\n".join(new_pids))

        prog_cb(100)
        elapsed = time.perf_counter() - t_all
        summary = (
            f"Export New Complete in {elapsed:.2f}s!\n"
            f"Total Current: {len(curr_data):,} | Back: {back_count:,} | New Rows: {len(new_rows):,}\n"
            f"Unique New PartIDs: {len(new_pids):,} (saved: {ids_path})"
        )
        log_cb(summary.replace("\n", " | "))
        done_cb(True, summary)
    except Exception as e:
        log_cb(f"ERROR: {e}")
        done_cb(False, str(e))


def run_pipeline(
    prev_path,
    curr_path,
    master_path,
    tool_mapping_path,
    tool_mapping_mode,
    sourcing_path,
    sourcing_mode,
    out_xlsx_path,
    extra_specs,
    save_parquet_cache,
    engine,
    summary_months_spec,
    range_from,
    range_to,
    export_splits,
    split_mode,
    log_cb,
    prog_cb,
    done_cb,
):
    t_all = time.perf_counter()
    try:
        curr_rows = read_sheet_rows_fast(curr_path, log_cb=log_cb, label="Current Week")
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
        prog_cb(15)

        prev_rows = read_sheet_rows_fast(prev_path, log_cb=log_cb, label="Last Week")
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
        prog_cb(32)

        new_needed_pids = needed_pids - prev_map.keys()
        master_map = {}
        if master_path and new_needed_pids:
            master_rows = read_sheet_rows_fast(master_path, log_cb=log_cb, label="Master")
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
            log_cb(f"Indexed {len(master_map):,} matching New PartIDs from Master.")
        prog_cb(48)

        t_merge = time.perf_counter()
        out_rows = []
        back_count = 0
        new_count = 0
        master_matched = 0
        missing_master_pids = []
        seen_missing = set()

        for r, pid in zip(curr_data, curr_pids_list):
            if pid and pid in prev_map:
                back_count += 1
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
        prog_cb(60)

        if tool_mapping_path:
            out_rows = apply_tool_mapping_workbook(out_rows, tool_mapping_path, mode=tool_mapping_mode, log_cb=log_cb)
        prog_cb(65)

        out_rows = apply_sourcing_status_workbook(out_rows, sourcing_path, mode="replace_all", log_cb=log_cb)
        out_rows = apply_side_from_final_status(out_rows, log_cb=log_cb)
        prog_cb(68)

        if extra_specs:
            out_rows = apply_extra_lookups(BOOK6_TEMPLATE_HEADERS, out_rows, extra_specs, log_cb=log_cb)
        prog_cb(70)

        out_rows = apply_status_rules(out_rows, log_cb=log_cb)
        prog_cb(73)

        if save_parquet_cache and HAS_PYARROW:
            pq_cache_path = os.path.splitext(out_xlsx_path)[0] + "_cache.parquet"
            write_parquet_rows(pq_cache_path, BOOK6_TEMPLATE_HEADERS, out_rows, log_cb=log_cb)

        if missing_master_pids:
            miss_path = os.path.splitext(out_xlsx_path)[0] + "_Missing_In_Master.txt"
            with open(miss_path, "w", encoding="utf-8") as f:
                f.write("\n".join(missing_master_pids))
            log_cb(f"Missing in Master: {len(missing_master_pids):,} (saved: {miss_path})")

        summary_rows, excluded_done = compute_summary_rows(out_rows)
        gt = summary_rows[-1]
        log_cb(
            f"Summary (excl. Done={excluded_done:,}) -> Total={gt[2]:,} (BACK={gt[3]:,}, New={gt[4]:,}) | "
            f"Pri={gt[5]:,} (BACK={gt[6]:,}, New={gt[7]:,})"
        )

        monthly_summary_rows, m_matched, m_no_date, range_label = compute_monthly_side_summary(
            out_rows,
            selected_months_spec=summary_months_spec,
            range_from=range_from,
            range_to=range_to,
        )
        m_gt = monthly_summary_rows[-1]
        log_cb(
            f"Monthly_Summary (NotDone|Site={m_matched:,}, NoDate={m_no_date:,}, "
            f"Range='{range_label}') -> "
            f"Total={m_gt[2]:,} | Back(LC={m_gt[3]:,}, SRC={m_gt[4]:,}) | New(LC={m_gt[5]:,}, SRC={m_gt[6]:,})"
        )

        write_xlsx_single_atomic(
            out_xlsx_path,
            BOOK6_TEMPLATE_HEADERS,
            out_rows,
            sheet_name="Sheet1",
            log_cb=log_cb,
            prog_cb=prog_cb,
            prog_start=75,
            prog_end=99,
            engine=engine,
            summary_rows=summary_rows,
            monthly_summary_rows=monthly_summary_rows,
        )

        split_summary_line = ""
        if export_splits:
            prog_cb(99)
            created_splits, split_counts = export_split_reports(
                out_xlsx_path,
                BOOK6_TEMPLATE_HEADERS,
                out_rows,
                mode=split_mode,
                engine=engine,
                log_cb=log_cb,
                write_manifest=True,
            )
            split_summary_line = (
                f"\nSplits ({split_mode}): DS&PL={split_counts['ds_pl']:,}, "
                f"NeedRun={split_counts['need_run']:,}, CS_Run={split_counts['cs_run']:,} "
                f"({len(created_splits)} file(s))"
            )

        prog_cb(100)
        elapsed = time.perf_counter() - t_all
        summary = (
            f"Completed in {elapsed:.2f}s!\n"
            f"Total Rows: {back_count + new_count:,} | Back: {back_count:,} | New: {new_count:,}\n"
            f"Matched in Master: {master_matched:,} | Tool Mapping: {'Yes' if tool_mapping_path else 'No'} | Extra: {len(extra_specs)}\n"
            f"Single XLSX Saved: {out_xlsx_path}{split_summary_line}"
        )
        log_cb(summary.replace("\n", " | "))
        done_cb(True, summary)
    except Exception as e:
        log_cb(f"ERROR: {e}")
        done_cb(False, str(e))


class _Canvas3DButton(tk.Canvas):
    """Beveled 3D pill/rounded button with shadow and press elevation."""
    def __init__(self, parent, text, bg_color, fg_color="#FFFFFF", width=210, height=40, command=None):
        super().__init__(parent, width=width, height=height, bg=parent["bg"], highlightthickness=0, cursor="hand2")
        self.text = text
        self.bg_color = bg_color
        self.fg_color = fg_color
        self.w = width
        self.h = height
        self.command = command
        self._enabled = True
        self._pressed = False
        self._draw()
        self.bind("<ButtonPress-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)
        self.bind("<Enter>", lambda _e: self._draw(hover=True))
        self.bind("<Leave>", lambda _e: self._on_leave())

    @staticmethod
    def _shade(hex_color, factor):
        hex_color = hex_color.lstrip("#")
        r = max(0, min(255, int(int(hex_color[0:2], 16) * factor)))
        g = max(0, min(255, int(int(hex_color[2:4], 16) * factor)))
        b = max(0, min(255, int(int(hex_color[4:6], 16) * factor)))
        return f"#{r:02x}{g:02x}{b:02x}"

    def _draw(self, hover=False):
        self.delete("all")
        base = self.bg_color if self._enabled else "#94A3B8"
        shadow = self._shade(base, 0.62)
        top_hi = self._shade(base, 1.16 if hover else 1.06)
        dy = 2 if (self._pressed and self._enabled) else 0
        depth = 2 if (not self._pressed and self._enabled) else 1

        # Bottom 3D lip/shadow
        self.create_rectangle(2, 5 + depth, self.w - 2, self.h - 1, fill=shadow, outline=shadow)
        # Main face
        self.create_rectangle(2, 2 + dy, self.w - 2, self.h - 3 + dy, fill=base, outline=shadow)
        # Top highlight bevel
        self.create_line(3, 3 + dy, self.w - 3, 3 + dy, fill=top_hi, width=2)
        self.create_text(self.w // 2, (self.h - 1) // 2 + dy, text=self.text, fill=self.fg_color, font=("Segoe UI", 9, "bold"))

    def _on_press(self, _e):
        if not self._enabled:
            return
        self._pressed = True
        self._draw(hover=True)

    def _on_release(self, _e):
        if not self._enabled:
            return
        was_pressed = self._pressed
        self._pressed = False
        self._draw(hover=True)
        if was_pressed and self.command:
            self.command()

    def _on_leave(self):
        self._pressed = False
        self._draw(hover=False)

    def set_enabled(self, enabled):
        self._enabled = enabled
        self.configure(cursor="hand2" if enabled else "arrow")
        self._draw()


class _Card3D(tk.Canvas):
    """Elevated 3D file dropzone card with layered shadow, badge pill, and click-to-select."""
    def __init__(self, parent, title, subtitle, badge_text, accent, var, cmd, is_save=False):
        super().__init__(parent, height=96, bg="#E8EEF5", highlightthickness=0, cursor="hand2")
        self.title = title
        self.subtitle = subtitle
        self.badge_text = badge_text
        self.accent = accent
        self.var = var
        self.cmd = cmd
        self.is_save = is_save
        self._hover = False

        self.bind("<Configure>", lambda _e: self._redraw())
        self.bind("<Button-1>", lambda _e: self.cmd())
        self.bind("<Enter>", lambda _e: self._set_hover(True))
        self.bind("<Leave>", lambda _e: self._set_hover(False))
        self.var.trace_add("write", lambda *_a: self._redraw())

    def _set_hover(self, val):
        self._hover = val
        self._redraw()

    def _redraw(self):
        self.delete("all")
        w = max(self.winfo_width(), 220)
        h = max(self.winfo_height(), 90)
        val = self.var.get().strip()
        lift = -1 if self._hover else 0

        # Layered drop shadow
        self.create_rectangle(6, 8, w - 2, h - 1, fill="#CBD5E1", outline="#CBD5E1")
        border_col = self.accent if (val or self._hover) else "#D8E1EB"
        face_col = "#F8FBFF" if val else "#FFFFFF"

        # Card body
        self.create_rectangle(2, 2 + lift, w - 6, h - 5 + lift, fill=face_col, outline=border_col, width=2 if val else 1)
        # Left 3D accent strip
        self.create_rectangle(2, 2 + lift, 8, h - 5 + lift, fill=self.accent, outline=self.accent)

        # Icon tile
        self.create_rectangle(16, 12 + lift, 42, 38 + lift, fill=self.accent, outline=self.accent)
        icon_sym = "↓" if self.is_save else "▤"
        self.create_text(29, 25 + lift, text=icon_sym, fill="#FFFFFF", font=("Segoe UI", 11, "bold"))

        # Title & subtitle
        self.create_text(52, 17 + lift, text=self.title, anchor="nw", fill="#0F172A", font=("Segoe UI", 9, "bold"))
        self.create_text(52, 32 + lift, text=self.subtitle, anchor="nw", fill="#64748B", font=("Segoe UI", 8))

        # Status pill badge (top-right)
        pill_bg = "#DCFCE7" if val else "#F1F5F9"
        pill_fg = "#166534" if val else self.accent
        pill_txt = "LOADED" if val else self.badge_text
        pw = max(54, len(pill_txt) * 7 + 14)
        self.create_rectangle(w - 14 - pw, 12 + lift, w - 14, 28 + lift, fill=pill_bg, outline=pill_bg)
        self.create_text(w - 14 - pw / 2, 20 + lift, text=pill_txt, fill=pill_fg, font=("Segoe UI", 7, "bold"))

        # Path recessed field
        box_y1 = 54 + lift
        box_y2 = h - 11 + lift
        self.create_rectangle(16, box_y1, w - 14, box_y2, fill="#F1F5F9", outline="#CBD5E1")
        if val:
            disp = f"{os.path.basename(val)}  —  {val}"
            disp_col = "#0F172A"
        else:
            disp = "Click to choose output path" if self.is_save else "Click to choose file"
            disp_col = "#64748B"
        self.create_text(24, (box_y1 + box_y2) / 2, text=disp, anchor="w", fill=disp_col, font=("Consolas", 8))


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Weekly Report Merger v24 (3D) — Eng. Ahmed Bahgat")
        self.geometry("1020x820")
        self.configure(bg="#E8EEF5")

        self.prev_var = tk.StringVar()
        self.curr_var = tk.StringVar()
        self.new_out_var = tk.StringVar()
        self.master_var = tk.StringVar()
        self.tool_map_var = tk.StringVar()
        self.tool_mode_var = tk.StringVar(value="fill_blanks")
        self.sourcing_var = tk.StringVar()
        self.sourcing_mode_var = tk.StringVar(value="replace_all")
        self.out_var = tk.StringVar()
        self.engine_var = tk.StringVar(value="xlsxwriter" if HAS_XLSXWRITER else "openpyxl")
        self.cache_var = tk.BooleanVar(value=bool(HAS_PYARROW))
        self.summary_months_var = tk.StringVar(value="")
        self.range_from_var = tk.StringVar(value="")
        self.range_to_var = tk.StringVar(value="")
        self.export_splits_var = tk.BooleanVar(value=True)
        self.split_mode_var = tk.StringVar(value="separate_files")

        self.extra_key_var = tk.StringVar(value="PartID")
        self.extra_mode_var = tk.StringVar(value="fill_blanks")
        self.extra_specs = []

        self._build_ui()

    def _build_ui(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TNotebook", background="#E8EEF5", borderwidth=0)
        style.configure("TNotebook.Tab", background="#DCE4EE", foreground="#334155", padding=[14, 7], font=("Segoe UI", 9, "bold"))
        style.map("TNotebook.Tab", background=[("selected", "#FFFFFF")], foreground=[("selected", "#0F172A")])
        style.configure("Blue3D.Horizontal.TProgressbar", troughcolor="#CBD5E1", background="#2563EB", bordercolor="#94A3B8", thickness=14)

        # 3D Top Header Bar
        header_bar = tk.Frame(self, bg="#0F172A", padx=18, pady=12)
        header_bar.pack(fill="x")
        tk.Label(
            header_bar,
            text="Weekly Report Merger v24 — 3D Book6 Pipeline",
            font=("Segoe UI", 13, "bold"),
            bg="#0F172A",
            fg="#F8FAFC",
        ).pack(side="left")

        pill_right = tk.Frame(header_bar, bg="#0F172A")
        pill_right.pack(side="right")
        tk.Label(pill_right, text="● Sourcing: replace_all", bg="#1E293B", fg="#38BDF8", font=("Segoe UI", 8, "bold"), padx=10, pady=3).pack(side="left", padx=(0, 6))
        tk.Label(pill_right, text="● 11 Dates Formatted", bg="#1E293B", fg="#34D399", font=("Segoe UI", 8, "bold"), padx=10, pady=3).pack(side="left")

        main_pane = tk.PanedWindow(self, orient="vertical", sashrelief="raised", sashwidth=6, bg="#CBD5E1")
        main_pane.pack(fill="both", expand=True, padx=12, pady=(8, 4))

        top_container = tk.Frame(main_pane, bg="#E8EEF5")
        bottom = tk.Frame(main_pane, bg="#E8EEF5", padx=4, pady=4)
        main_pane.add(top_container, minsize=330, stretch="always")
        main_pane.add(bottom, minsize=170, stretch="never")

        notebook = ttk.Notebook(top_container)
        notebook.pack(fill="both", expand=True)

        tab_main_host = tk.Frame(notebook, bg="#E8EEF5")
        tab_extra = tk.Frame(notebook, bg="#E8EEF5", padx=10, pady=8)
        notebook.add(tab_main_host, text="1. Core Merge & Export")
        notebook.add(tab_extra, text="2. Extra Lookup Files")

        canvas = tk.Canvas(tab_main_host, bg="#E8EEF5", highlightthickness=0)
        v_scroll = ttk.Scrollbar(tab_main_host, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=v_scroll.set)
        v_scroll.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        tab_main = tk.Frame(canvas, bg="#E8EEF5", padx=10, pady=8)
        canvas_win = canvas.create_window((0, 0), window=tab_main, anchor="nw")

        canvas.bind("<Configure>", lambda e: canvas.itemconfigure(canvas_win, width=e.width))
        tab_main.bind("<Configure>", lambda _e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(int(-1 * (e.delta / 120)), "units") if e.delta else None, add="+")

        drop_grid = tk.Frame(tab_main, bg="#E8EEF5")
        drop_grid.pack(fill="x", pady=(0, 8))
        drop_grid.columnconfigure(0, weight=1, uniform="dz3d")
        drop_grid.columnconfigure(1, weight=1, uniform="dz3d")

        drop_specs = [
            (0, 0, "Last Week File (.xlsb / .xlsx)", "Baseline for Back/New & PartID filtering", "INPUT", "#2563EB", self.prev_var, self._pick_prev, False),
            (0, 1, "Current Week File (.xlsx / .xlsb)", "Source rows to compare, extract, or merge", "INPUT", "#0F766E", self.curr_var, self._pick_curr, False),
            (1, 0, "Master File for New Rows", "DB export with master cols for New PartIDs", "MASTER", "#4F46E5", self.master_var, self._pick_master, False),
            (1, 1, "Tool Mapping Workbook (.xlsx)", "Tool Falg (P) & Mapping (R, S)", "MAPPING", "#D97706", self.tool_map_var, self._pick_tool_map, False),
            (2, 0, "Sourcing Status Workbook (.xlsx)", "Shifts V,W -> T,U; replace_all -> V,W", "OUTPUT", "#7C3AED", self.sourcing_var, self._pick_sourcing, False),
            (2, 1, "Export New Only Output", "Saves New rows + *_PartIDs.txt", "EXTRACT", "#0D9488", self.new_out_var, self._pick_new_out, True),
            (3, 0, "Final Single Output (.xlsx)", "Direct Book6 XLSX + Summary + Splits", "SAVE", "#1D4ED8", self.out_var, self._pick_out, True),
        ]

        for r_idx, c_idx, title, sub, badge, accent, var, cmd, is_save in drop_specs:
            card = _Card3D(drop_grid, title, sub, badge, accent, var, cmd, is_save=is_save)
            card.grid(row=r_idx, column=c_idx, sticky="nsew", padx=(0 if c_idx == 0 else 6, 6 if c_idx == 0 else 0), pady=4)

        # Execution Options 3D Panel
        card_run = tk.LabelFrame(tab_main, text="Execution Options", bg="#FFFFFF", fg="#0F172A", font=("Segoe UI", 10, "bold"), padx=12, pady=10, relief="groove", bd=2)
        card_run.pack(fill="x", pady=(2, 4))

        opt_row = tk.Frame(card_run, bg="#FFFFFF")
        opt_row.pack(fill="x")
        tk.Label(opt_row, text="XLSX Engine:", bg="#FFFFFF", fg="#334155").pack(side="left")
        ttk.Combobox(opt_row, textvariable=self.engine_var, values=["xlsxwriter", "openpyxl"], state="readonly", width=12).pack(side="left", padx=(6, 12))
        tk.Label(opt_row, text="Tool Mode:", bg="#FFFFFF", fg="#334155").pack(side="left")
        ttk.Combobox(opt_row, textvariable=self.tool_mode_var, values=["fill_blanks", "overwrite"], state="readonly", width=12).pack(side="left", padx=(6, 12))
        tk.Checkbutton(opt_row, text="Parquet Cache", variable=self.cache_var, bg="#FFFFFF", fg="#334155").pack(side="left")
        tk.Label(opt_row, text="From:", bg="#FFFFFF", fg="#334155").pack(side="left", padx=(10, 3))
        tk.Entry(opt_row, textvariable=self.range_from_var, width=10, relief="solid", bd=1).pack(side="left")
        tk.Label(opt_row, text="To:", bg="#FFFFFF", fg="#334155").pack(side="left", padx=(6, 3))
        tk.Entry(opt_row, textvariable=self.range_to_var, width=10, relief="solid", bd=1).pack(side="left")
        tk.Label(opt_row, text="(YYYY-MM / MM-YYYY)", bg="#FFFFFF", fg="#64748B", font=("Segoe UI", 8)).pack(side="left", padx=(4, 0))

        opt_row2 = tk.Frame(card_run, bg="#FFFFFF")
        opt_row2.pack(fill="x", pady=(8, 0))
        tk.Checkbutton(opt_row2, text="Export Split Reports", variable=self.export_splits_var, bg="#FFFFFF", fg="#334155").pack(side="left")
        tk.Label(opt_row2, text="Split Format:", bg="#FFFFFF", fg="#334155").pack(side="left", padx=(12, 4))
        ttk.Combobox(opt_row2, textvariable=self.split_mode_var, values=["separate_files", "sheets_in_workbook"], state="readonly", width=20).pack(side="left")
        tk.Label(opt_row2, text="Sourcing: replace_all (forced)", bg="#FFFFFF", fg="#7C3AED", font=("Segoe UI", 8, "bold")).pack(side="right")

        btn_row = tk.Frame(card_run, bg="#FFFFFF")
        btn_row.pack(fill="x", pady=(12, 0))

        self.export_new_btn = _Canvas3DButton(
            btn_row,
            text="1. Export New Only (+ PartIDs)",
            bg_color="#0F766E",
            width=235,
            height=40,
            command=self._start_export_new,
        )
        self.export_new_btn.pack(side="left")

        self.run_btn = _Canvas3DButton(
            btn_row,
            text="2. Run Merge & Export Single XLSX",
            bg_color="#2563EB",
            width=270,
            height=40,
            command=self._start_pipeline,
        )
        self.run_btn.pack(side="right")

        # Extra Lookup Tab
        ctrl = tk.Frame(tab_extra, bg="#FFFFFF", padx=12, pady=10, relief="groove", bd=2)
        ctrl.pack(fill="x", pady=(0, 8))
        tk.Label(ctrl, text="Key Column:", bg="#FFFFFF", fg="#334155").pack(side="left")
        tk.Entry(ctrl, textvariable=self.extra_key_var, width=14, relief="solid", bd=1).pack(side="left", padx=(4, 14))
        tk.Label(ctrl, text="Mode:", bg="#FFFFFF", fg="#334155").pack(side="left")
        ttk.Combobox(ctrl, textvariable=self.extra_mode_var, values=["fill_blanks", "overwrite"], state="readonly", width=14).pack(side="left", padx=(4, 14))
        tk.Button(ctrl, text="+ Add Lookup File", bg="#0F766E", fg="white", relief="flat", padx=12, pady=4, command=self._add_extra).pack(side="left")
        tk.Button(ctrl, text="Remove Selected", bg="#E2E8F0", fg="#0F172A", relief="flat", padx=10, pady=4, command=self._remove_extra).pack(side="left", padx=(6, 0))

        cols = ("priority", "file", "key", "mode")
        self.extra_tree = ttk.Treeview(tab_extra, columns=cols, show="headings", height=9)
        for c, w in [("priority", 70), ("file", 580), ("key", 110), ("mode", 120)]:
            self.extra_tree.heading(c, text=c.capitalize())
            self.extra_tree.column(c, width=w, anchor="w")
        self.extra_tree.pack(fill="both", expand=True)

        # Bottom Progress + 3D Log
        self.prog = ttk.Progressbar(bottom, style="Blue3D.Horizontal.TProgressbar", mode="determinate", maximum=100)
        self.prog.pack(fill="x", pady=(0, 6))

        log_header = tk.Frame(bottom, bg="#E8EEF5")
        log_header.pack(fill="x", pady=(0, 3))
        tk.Label(log_header, text="Execution Log", font=("Segoe UI", 9, "bold"), bg="#E8EEF5", fg="#0F172A").pack(side="left")
        tk.Button(log_header, text="Clear Log", font=("Segoe UI", 8), bg="#CBD5E1", fg="#0F172A", relief="flat", padx=8, pady=1, command=self._clear_log).pack(side="right")

        log_frame = tk.Frame(bottom, bg="#0F172A", padx=2, pady=2)
        log_frame.pack(fill="both", expand=True)
        log_scroll = ttk.Scrollbar(log_frame, orient="vertical")
        self.log = tk.Text(log_frame, height=8, bg="#0F172A", fg="#E2E8F0", insertbackground="#38BDF8", font=("Consolas", 9), state="disabled", yscrollcommand=log_scroll.set, wrap="none")
        log_hscroll = ttk.Scrollbar(bottom, orient="horizontal", command=self.log.xview)
        log_scroll.configure(command=self.log.yview)
        self.log.configure(xscrollcommand=log_hscroll.set)
        log_scroll.pack(side="right", fill="y")
        self.log.pack(side="left", fill="both", expand=True)
        log_hscroll.pack(fill="x")

        footer = tk.Frame(self, bg="#CBD5E1", padx=16, pady=6)
        footer.pack(fill="x", side="bottom")
        tk.Label(footer, text="ENG Ahmed Bahgat — Weekly Report Merger v24 (3D)", font=("Segoe UI", 8), bg="#CBD5E1", fg="#334155").pack(side="left")

    def _pick_prev(self):
        p = filedialog.askopenfilename(filetypes=[("Reports", "*.xlsb *.xlsx *.parquet *.csv *.txt"), ("All Files", "*.*")])
        if p:
            self.prev_var.set(p)

    def _pick_curr(self):
        p = filedialog.askopenfilename(filetypes=[("Reports", "*.xlsx *.xlsb *.parquet *.csv *.txt"), ("All Files", "*.*")])
        if p:
            self.curr_var.set(p)
            base = os.path.splitext(p)[0]
            if not self.new_out_var.get():
                self.new_out_var.set(f"{base}_New_Only.xlsx")
            if not self.out_var.get():
                self.out_var.set(f"{base}_Merged.xlsx")

    def _pick_new_out(self):
        p = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Workbook", "*.xlsx"), ("Parquet", "*.parquet"), ("TXT", "*.txt")])
        if p:
            self.new_out_var.set(p)

    def _pick_master(self):
        p = filedialog.askopenfilename(filetypes=[("Master", "*.xlsx *.xlsb *.parquet *.csv *.txt"), ("All Files", "*.*")])
        if p:
            self.master_var.set(p)

    def _pick_tool_map(self):
        p = filedialog.askopenfilename(filetypes=[("Excel Workbook", "*.xlsx *.xlsb *.xlsm"), ("All Files", "*.*")])
        if p:
            self.tool_map_var.set(p)

    def _pick_sourcing(self):
        p = filedialog.askopenfilename(filetypes=[("Excel Workbook", "*.xlsx *.xlsb *.xlsm"), ("All Files", "*.*")])
        if p:
            self.sourcing_var.set(p)

    def _pick_out(self):
        p = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel Workbook", "*.xlsx")])
        if p:
            self.out_var.set(p)

    def _add_extra(self):
        paths = filedialog.askopenfilenames(filetypes=[("Lookup Files", "*.xlsx *.xlsb *.parquet *.csv *.txt"), ("All Files", "*.*")])
        if not paths:
            return
        key_col = self.extra_key_var.get().strip() or "PartID"
        mode = self.extra_mode_var.get()
        for p in paths:
            prio = len(self.extra_specs) + 1
            spec = {"priority": prio, "path": p, "key_col": key_col, "mode": mode}
            self.extra_specs.append(spec)
            self.extra_tree.insert("", "end", values=(prio, p, key_col, mode))

    def _remove_extra(self):
        sel = self.extra_tree.selection()
        if not sel:
            return
        indices = sorted([self.extra_tree.index(item) for item in sel], reverse=True)
        for item in sel:
            self.extra_tree.delete(item)
        for idx in indices:
            if 0 <= idx < len(self.extra_specs):
                self.extra_specs.pop(idx)
        for i, spec in enumerate(self.extra_specs, start=1):
            spec["priority"] = i
        self.extra_tree.delete(*self.extra_tree.get_children())
        for spec in self.extra_specs:
            self.extra_tree.insert("", "end", values=(spec["priority"], spec["path"], spec["key_col"], spec["mode"]))

    def _clear_log(self):
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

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
        self.export_new_btn.set_enabled(enabled)
        self.run_btn.set_enabled(enabled)

    def _done(self, ok, msg):
        def _ui():
            self._set_buttons(True)
            if ok:
                messagebox.showinfo("Done", msg)
            else:
                messagebox.showerror("Error", msg)
        self.after(0, _ui)

    def _start_export_new(self):
        prev_p = self.prev_var.get().strip()
        curr_p = self.curr_var.get().strip()
        new_out_p = self.new_out_var.get().strip()
        if not prev_p or not curr_p or not new_out_p:
            messagebox.showwarning("Missing Files", "Please select Last Week, Current Week, and New Rows output path.")
            return
        self._set_buttons(False)
        self.prog.configure(value=0)
        threading.Thread(
            target=run_extract_new,
            args=(prev_p, curr_p, new_out_p, self._append_log, self._set_prog, self._done),
            daemon=True,
        ).start()

    def _start_pipeline(self):
        prev_p = self.prev_var.get().strip()
        curr_p = self.curr_var.get().strip()
        master_p = self.master_var.get().strip()
        tool_map_p = self.tool_map_var.get().strip()
        sourcing_p = self.sourcing_var.get().strip()
        out_p = self.out_var.get().strip()
        if not prev_p or not curr_p or not out_p:
            messagebox.showwarning("Missing Files", "Please select Last Week, Current Week, and Output XLSX path.")
            return
        self._set_buttons(False)
        self.prog.configure(value=0)
        threading.Thread(
            target=run_pipeline,
            args=(
                prev_p,
                curr_p,
                master_p,
                tool_map_p,
                self.tool_mode_var.get(),
                sourcing_p,
                self.sourcing_mode_var.get(),
                out_p,
                list(self.extra_specs),
                self.cache_var.get(),
                self.engine_var.get(),
                self.summary_months_var.get().strip(),
                self.range_from_var.get().strip(),
                self.range_to_var.get().strip(),
                self.export_splits_var.get(),
                self.split_mode_var.get(),
                self._append_log,
                self._set_prog,
                self._done,
            ),
            daemon=True,
        ).start()


if __name__ == "__main__":
    App().mainloop()
