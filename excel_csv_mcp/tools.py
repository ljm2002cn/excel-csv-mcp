"""The three MCP tools, implemented as plain functions."""

import datetime
import os
import re

from .tables import as_number, read_table, text, write_csv

INVISIBLE = dict.fromkeys(map(ord, "\u200b\u200c\u200d\ufeff"), None)

DATE_ISO = re.compile(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$")
DATE_ISO_TIME = re.compile(
    r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})[ T](\d{1,2}):(\d{2})(?::(\d{2}))?$"
)
DATE_DMY_MDY = re.compile(r"^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$")
DATE_CJK = re.compile(r"^(\d{4})年(\d{1,2})月(\d{1,2})日$")
THOUSANDS = re.compile(r"^-?\d{1,3}(,\d{3})+(\.\d+)?$")
PLAIN_NUMBER = re.compile(r"^-?\d+(\.\d+)?$")


def _key_index(header, key):
    if key not in header:
        raise ValueError(f"key column {key!r} not found; columns: {header}")
    return header.index(key)


def _clean_string(value):
    s = value.replace("\xa0", " ").translate(INVISIBLE).strip()
    return s


# ---------------------------------------------------------------- merge_csv


def merge_csv(paths, out, key=None, keep_last=False):
    if not paths:
        raise ValueError("paths must contain at least one CSV file")
    columns, tagged = [], []
    per_file = []
    for p in paths:
        header, rows, fmt = read_table(p)
        if fmt != "csv":
            raise ValueError(f"merge_csv reads CSV files only, got {p}")
        for h in header:
            if h not in columns:
                columns.append(h)
        index = {h: i for i, h in enumerate(header)}
        kept = 0
        for row in rows:
            if not any(text(c).strip() for c in row):
                continue
            values = [text(c).strip() for c in row]
            aligned = [
                values[index[h]] if h in index and index[h] < len(values) else ""
                for h in columns
            ]
            tagged.append((aligned, os.path.basename(p)))
            kept += 1
        per_file.append({"file": os.path.basename(p), "rows": kept})

    rows_in = len(tagged)
    duplicates = 0
    if key:
        ki = _key_index(columns, key)
        seen = {}
        deduped = []
        for row, src in tagged:
            k = row[ki]
            if k in seen:
                duplicates += 1
                if keep_last:
                    deduped[seen[k]] = (row, src)
                continue
            seen[k] = len(deduped)
            deduped.append((row, src))
        tagged = deduped

    header = columns + ["source_file"]
    write_csv(out, header, [[*row, src] for row, src in tagged])
    return {
        "files": per_file,
        "rows_in": rows_in,
        "duplicates_removed": duplicates,
        "dedupe": f"by {key!r}, keep {'last' if keep_last else 'first'}" if key else "none",
        "rows_out": len(tagged),
        "columns": columns,
        "out": os.path.abspath(out),
    }


# --------------------------------------------------------------- clean_xlsx


def _iso_from_parts(y, m, d):
    return datetime.date(int(y), int(m), int(d)).isoformat()


def _normalize_date_string(s):
    """Return (iso_string, None) or (None, 'ambiguous'|'invalid') or (None, None)."""
    m = DATE_ISO_TIME.match(s)
    if m:
        y, mo, d, hh, mm, ss = m.groups()
        dt = datetime.datetime(int(y), int(mo), int(d), int(hh), int(mm), int(ss or 0))
        if dt.time() == datetime.time():
            return dt.date().isoformat(), None
        return dt.strftime("%Y-%m-%d %H:%M:%S"), None
    m = DATE_ISO.match(s)
    if m:
        try:
            return _iso_from_parts(*m.groups()), None
        except ValueError:
            return None, "invalid"
    m = DATE_CJK.match(s)
    if m:
        try:
            return _iso_from_parts(*m.groups()), None
        except ValueError:
            return None, "invalid"
    m = DATE_DMY_MDY.match(s)
    if m:
        a, b, y = (int(x) for x in m.groups())
        if a > 12:
            day, month = a, b
        elif b > 12:
            month, day = a, b
        else:
            return None, "ambiguous"
        try:
            return datetime.date(y, month, day).isoformat(), None
        except ValueError:
            return None, "invalid"
    return None, None


def _to_number(s):
    if THOUSANDS.match(s):
        s = s.replace(",", "")
    elif not PLAIN_NUMBER.match(s):
        return None
    value = float(s)
    return int(value) if value.is_integer() else value


def clean_xlsx(path, out, date_columns=None, number_columns=None):
    from openpyxl import load_workbook

    if not path.lower().endswith(".xlsx"):
        raise ValueError("clean_xlsx accepts .xlsx only (save .xls/.xlsm as .xlsx first)")
    wb = load_workbook(path)
    sheets = []
    total = {"cells_trimmed": 0, "dates_normalized": 0, "numbers_converted": 0}

    for ws in wb.worksheets:
        header = [text(c.value).strip() for c in ws[1]]
        if not any(header):
            sheets.append({"sheet": ws.title, "skipped": "no header row"})
            continue
        stats = {
            "sheet": ws.title,
            "rows": max(ws.max_row - 1, 0),
            "cells_trimmed": 0,
            "dates_normalized": 0,
            "ambiguous_dates_left": 0,
            "numbers_converted": 0,
        }

        for row in ws.iter_rows(min_row=2):
            for cell in row:
                value = cell.value
                col = header[cell.column - 1] if cell.column - 1 < len(header) else ""
                if isinstance(value, str):
                    cleaned = _clean_string(value)
                    if cleaned != value:
                        cell.value = cleaned
                        stats["cells_trimmed"] += 1
                        value = cleaned
                if isinstance(value, (datetime.datetime, datetime.date)):
                    if col in (date_columns or []) or date_columns is None:
                        has_time = isinstance(value, datetime.datetime) and value.time() != datetime.time()
                        cell.number_format = "yyyy-mm-dd hh:mm" if has_time else "yyyy-mm-dd"
                        stats["dates_normalized"] += 1
                elif isinstance(value, str) and value:
                    iso, problem = _normalize_date_string(value)
                    if iso:
                        cell.value = iso
                        cell.number_format = "General"
                        stats["dates_normalized"] += 1
                    elif problem == "ambiguous":
                        stats["ambiguous_dates_left"] += 1

        if number_columns is None:
            # Never auto-convert identifier columns (Order ID, customer_id, ...).
            candidates = [
                i for i, h in enumerate(header)
                if not (h.lower() == "id" or h.lower().endswith((" id", "_id")))
            ]
        else:
            missing = [c for c in number_columns if c not in header]
            if missing:
                raise ValueError(f"number_columns not found on sheet {ws.title!r}: {missing}")
            candidates = [header.index(c) for c in number_columns]

        for i in candidates:
            values = [ws.cell(row=r, column=i + 1).value for r in range(2, ws.max_row + 1)]
            values = [v for v in values if not (isinstance(v, str) and not v.strip())]
            if not values:
                continue
            numeric_strings = [v for v in values if isinstance(v, str) and _to_number(v) is not None]
            if number_columns is None:
                if not numeric_strings:
                    continue
                if any(isinstance(v, str) and _to_number(v) is None for v in values):
                    continue
            for r in range(2, ws.max_row + 1):
                cell = ws.cell(row=r, column=i + 1)
                if isinstance(cell.value, str):
                    n = _to_number(cell.value)
                    if n is not None:
                        cell.value = n
                        stats["numbers_converted"] += 1

        for k in ("cells_trimmed", "dates_normalized", "numbers_converted"):
            total[k] += stats[k]
        sheets.append(stats)

    if os.path.abspath(out) == os.path.abspath(path):
        tmp = out + ".tmp.xlsx"
        wb.save(tmp)
        wb.close()
        os.replace(tmp, out)
    else:
        d = os.path.dirname(os.path.abspath(out))
        os.makedirs(d, exist_ok=True)
        wb.save(out)
        wb.close()
    total.update({"sheets": sheets, "out": os.path.abspath(out)})
    return total


# -------------------------------------------------------------- diff_tables


def diff_tables(left, right, key, amount_column=None, out=None):
    lh, lrows, _ = read_table(left)
    rh, rrows, _ = read_table(right)
    li, ri = _key_index(lh, key), _key_index(rh, key)

    def index_rows(header, rows, ki):
        data, dups = {}, 0
        for row in rows:
            k = text(row[ki]).strip()
            if k == "":
                continue
            if k in data:
                dups += 1
                continue
            data[k] = row
        return data, dups

    left_map, left_dups = index_rows(lh, lrows, li)
    right_map, right_dups = index_rows(rh, rrows, ri)

    shared = sorted(set(left_map) & set(right_map))
    only_left = sorted(set(left_map) - set(right_map))
    only_right = sorted(set(right_map) - set(left_map))
    common_cols = [c for c in lh if c in rh and c != key]

    report = []
    for k in only_left:
        report.append([k, "only_in_left", "", "", ""])
    for k in only_right:
        report.append([k, "only_in_right", "", "", ""])

    changed = []
    for k in shared:
        lrow, rrow = left_map[k], right_map[k]
        for col in common_cols:
            lv = text(lrow[lh.index(col)]).strip()
            rv = text(rrow[rh.index(col)]).strip()
            if lv != rv:
                changed.append({"key": k, "column": col, "left": lv, "right": rv})
                report.append([k, "changed", col, lv, rv])

    amount_diffs, amount_total = [], 0.0
    if amount_column:
        if amount_column not in lh or amount_column not in rh:
            raise ValueError(f"amount column {amount_column!r} must exist in both tables")
        for k in shared:
            a = as_number(left_map[k][lh.index(amount_column)])
            b = as_number(right_map[k][rh.index(amount_column)])
            if a is None or b is None:
                continue
            if abs(b - a) > 0.005:
                amount_diffs.append(
                    {"key": k, "left": round(a, 2), "right": round(b, 2), "diff": round(b - a, 2)}
                )
                amount_total += abs(b - a)
                report.append([k, "amount_diff", amount_column, text(a), text(b)])

    out_path = None
    if out:
        write_csv(out, ["key", "status", "column", "left_value", "right_value"], report)
        out_path = os.path.abspath(out)

    return {
        "left": {"file": os.path.basename(left), "rows": len(lrows), "duplicate_keys_ignored": left_dups},
        "right": {"file": os.path.basename(right), "rows": len(rrows), "duplicate_keys_ignored": right_dups},
        "key": key,
        "matched": len(shared),
        "only_in_left": len(only_left),
        "only_in_right": len(only_right),
        "only_in_left_sample": only_left[:10],
        "only_in_right_sample": only_right[:10],
        "changed_cells": len(changed),
        "changed_sample": changed[:10],
        "amount_column": amount_column,
        "amount_diffs": len(amount_diffs),
        "amount_total_abs_diff": round(amount_total, 2),
        "amount_diff_sample": amount_diffs[:10],
        "report_rows": len(report),
        "out": out_path,
    }
