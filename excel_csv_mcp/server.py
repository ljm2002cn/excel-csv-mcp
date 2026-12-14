"""stdio MCP server: newline-delimited JSON-RPC 2.0, no third-party protocol libs."""

import json
import sys
import traceback

from . import __version__
from .tools import clean_xlsx, diff_tables, merge_csv

PROTOCOLS = ("2025-06-18", "2025-03-26", "2024-11-05")

TOOLS = [
    {
        "name": "merge_csv",
        "description": (
            "Merge several local CSV files into one table. Columns are aligned by header name; "
            "each output row gets a source_file column. Optionally keep only the first (or last) "
            "row per key column. Returns row counts and the written file path."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "paths": {"type": "array", "items": {"type": "string"},
                          "description": "Local CSV file paths, in the order you want them stacked."},
                "out": {"type": "string", "description": "Path of the merged CSV to write."},
                "key": {"type": "string",
                        "description": "Column name used for dedupe, e.g. 'Order ID'. Omit to keep all rows."},
                "keep_last": {"type": "boolean", "default": False,
                              "description": "Keep the last row per key instead of the first."},
            },
            "required": ["paths", "out"],
        },
    },
    {
        "name": "clean_xlsx",
        "description": (
            "Clean an .xlsx workbook and write a new copy. Trims leading/trailing spaces and "
            "invisible characters (including non-breaking space U+00A0), rewrites text dates as "
            "ISO YYYY-MM-DD, and converts text-stored numbers to real numbers. Returns a change "
            "summary per sheet."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "path": {"type": "string", "description": "Input .xlsx path."},
                "out": {"type": "string", "description": "Output .xlsx path (a copy; input is not modified)."},
                "date_columns": {"type": "array", "items": {"type": "string"},
                                 "description": "Column names treated as dates. Omit to apply date formatting/normalization in every column."},
                "number_columns": {"type": "array", "items": {"type": "string"},
                                   "description": "Column names where text numbers must become numbers. Omit to auto-detect columns that are fully numeric."},
            },
            "required": ["path", "out"],
        },
    },
    {
        "name": "diff_tables",
        "description": (
            "Reconcile two tables (CSV or XLSX) by an ID column. Reports matched keys, keys only "
            "in one side, changed cells, and per-key amount differences. Optionally writes a "
            "five-column diff report CSV."
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "left": {"type": "string", "description": "Left table path (.csv or .xlsx)."},
                "right": {"type": "string", "description": "Right table path (.csv or .xlsx)."},
                "key": {"type": "string", "description": "ID column present in both tables."},
                "amount_column": {"type": "string",
                                  "description": "Numeric column to compare per matched key, e.g. 'Amount'."},
                "out": {"type": "string", "description": "Optional path for the diff report CSV."},
            },
            "required": ["left", "right", "key"],
        },
    },
]

HANDLERS = {
    "merge_csv": lambda a: merge_csv(**a),
    "clean_xlsx": lambda a: clean_xlsx(**a),
    "diff_tables": lambda a: diff_tables(**a),
}


def _send(obj):
    sys.stdout.write(json.dumps(obj, ensure_ascii=False) + "\n")
    sys.stdout.flush()


def _tool_result(summary):
    return {
        "content": [{"type": "text", "text": json.dumps(summary, ensure_ascii=False, indent=2)}],
        "isError": False,
        "structuredContent": {"result": summary},
    }


def handle(msg):
    method = msg.get("method")
    params = msg.get("params") or {}

    if method == "initialize":
        requested = params.get("protocolVersion")
        return {
            "protocolVersion": requested if requested in PROTOCOLS else PROTOCOLS[0],
            "capabilities": {"tools": {"listChanged": False}},
            "serverInfo": {"name": "excel-csv-mcp", "version": __version__},
            "instructions": (
                "Local file tools for CSV and Excel cleanup. Nothing is uploaded: every tool "
                "reads and writes paths on this machine."
            ),
        }
    if method == "ping":
        return {}
    if method == "tools/list":
        return {"tools": TOOLS}
    if method == "tools/call":
        name = params.get("name")
        if name not in HANDLERS:
            raise LookupError(f"unknown tool: {name}")
        summary = HANDLERS[name](params.get("arguments") or {})
        return _tool_result(summary)
    raise LookupError(f"method not found: {method}")


def main():
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            msg = json.loads(line)
        except json.JSONDecodeError as e:
            _send({"jsonrpc": "2.0", "id": None,
                   "error": {"code": -32700, "message": f"parse error: {e}"}})
            continue
        if "id" not in msg:
            continue  # notification such as notifications/initialized
        try:
            result = handle(msg)
        except LookupError as e:
            _send({"jsonrpc": "2.0", "id": msg["id"], "error": {"code": -32601, "message": str(e)}})
        except (ValueError, FileNotFoundError) as e:
            _send({"jsonrpc": "2.0", "id": msg["id"],
                   "error": {"code": -32602, "message": str(e)}})
        except Exception as e:
            traceback.print_exc(file=sys.stderr)
            _send({"jsonrpc": "2.0", "id": msg["id"],
                   "error": {"code": -32603, "message": f"{type(e).__name__}: {e}"}})
        else:
            _send({"jsonrpc": "2.0", "id": msg["id"], "result": result})
