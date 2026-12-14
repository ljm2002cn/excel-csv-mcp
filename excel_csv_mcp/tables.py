"""Reading and writing CSV / XLSX tables. Standard library + openpyxl only."""

import csv
import os

ENCODINGS = ("utf-8-sig", "utf-8", "gb18030", "utf-16")


def read_csv(path):
    last_err = None
    for enc in ENCODINGS:
        try:
            with open(path, "r", encoding=enc, newline="") as f:
                sample = f.read(8192)
                f.seek(0)
                try:
                    dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
                except csv.Error:
                    dialect = csv.excel
                rows = list(csv.reader(f, dialect))
            return rows
        except UnicodeDecodeError as e:
            last_err = e
    raise ValueError(f"could not decode {path}: {last_err}")


def read_xlsx(path, sheet=None):
    from openpyxl import load_workbook

    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[sheet] if sheet else wb.active
    rows = []
    for row in ws.iter_rows(values_only=True):
        rows.append(["" if v is None else v for v in row])
    wb.close()
    return rows


def read_table(path, sheet=None):
    """Return (header, rows) for a .csv/.xlsx path. Rows keep native cell types."""
    ext = os.path.splitext(path)[1].lower()
    if not os.path.exists(path):
        raise FileNotFoundError(path)
    if ext in (".csv", ".tsv", ".txt"):
        raw = read_csv(path)
        fmt = "csv"
    elif ext == ".xlsx":
        raw = read_xlsx(path, sheet)
        fmt = "xlsx"
    else:
        raise ValueError(f"unsupported file type: {ext} (use .csv or .xlsx)")
    if not raw:
        return [], [], fmt
    width = max(len(r) for r in raw)
    raw = [list(r) + [""] * (width - len(r)) for r in raw]
    header = [str(c).strip() for c in raw[0]]
    body = [r for r in raw[1:] if any(str(c).strip() for c in r)]
    return header, body, fmt


def write_csv(path, header, rows):
    d = os.path.dirname(os.path.abspath(path))
    os.makedirs(d, exist_ok=True)
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(header)
        for r in rows:
            w.writerow(["" if c is None else c for c in r])


def text(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def as_number(value):
    """Return float for int/float cells and plain numeric strings, else None."""
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        s = value.strip()
        if not s:
            return None
        try:
            return float(s)
        except ValueError:
            return None
    return None
