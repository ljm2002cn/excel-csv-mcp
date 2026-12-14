"""Speak MCP stdio to `python -m excel_csv_mcp`, run all three tools, print the real transcript.

Usage (from the repo root):  python3 tests/selfcheck_client.py
"""

import csv
import json
import os
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "examples", "out")
EX = os.path.join(ROOT, "examples")

proc = subprocess.Popen(
    [sys.executable, "-m", "excel_csv_mcp"],
    cwd=ROOT, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
    text=True, bufsize=1,
)
next_id = 0


def rpc(method, params=None, notify=False):
    global next_id
    msg = {"jsonrpc": "2.0", "method": method}
    if params is not None:
        msg["params"] = params
    if notify:
        proc.stdin.write(json.dumps(msg) + "\n")
        proc.stdin.flush()
        return None
    next_id += 1
    msg["id"] = next_id
    proc.stdin.write(json.dumps(msg) + "\n")
    proc.stdin.flush()
    reply = json.loads(proc.stdout.readline())
    print(f"\n>>> {method}  id={msg['id']}")
    print(json.dumps(reply, ensure_ascii=False, indent=2))
    if "error" in reply:
        raise SystemExit(f"RPC error from {method}: {reply['error']}")
    return reply["result"]


def call(name, args):
    result = rpc("tools/call", {"name": name, "arguments": args})
    if result.get("isError"):
        raise SystemExit(f"tool {name} reported an error")
    return result["structuredContent"]["result"]


init = rpc("initialize", {
    "protocolVersion": "2025-06-18",
    "capabilities": {},
    "clientInfo": {"name": "selfcheck", "version": "1.0"},
})
rpc("notifications/initialized", notify=True)
tools = rpc("tools/list")["tools"]
print("\ntools:", [t["name"] for t in tools])

merged = call("merge_csv", {
    "paths": [os.path.join(EX, "merge", "inbox", f) for f in
              ("01-january.csv", "02-february.csv", "03-march.csv")],
    "key": "Order ID",
    "out": os.path.join(OUT, "merged.csv"),
})
cleaned = call("clean_xlsx", {
    "path": os.path.join(EX, "clean", "dirty.xlsx"),
    "out": os.path.join(OUT, "dirty.cleaned.xlsx"),
})
diffed = call("diff_tables", {
    "left": os.path.join(EX, "diff", "left.csv"),
    "right": os.path.join(EX, "diff", "right.csv"),
    "key": "Order ID",
    "amount_column": "Amount",
    "out": os.path.join(OUT, "diff-report.csv"),
})

assert merged["rows_in"] == 8, merged
assert merged["duplicates_removed"] == 1, merged
assert merged["rows_out"] == 7, merged
assert merged["columns"] == ["Order ID", "Customer", "Amount", "Country", "Tax"], merged

orders = next(s for s in cleaned["sheets"] if s["sheet"] == "Orders")
assert orders["dates_normalized"] == 5, orders
assert orders["ambiguous_dates_left"] == 1, orders
assert cleaned["numbers_converted"] == 8, cleaned

assert diffed["matched"] == 3, diffed
assert diffed["only_in_left"] == 1 and diffed["only_in_right"] == 1, diffed
assert diffed["changed_cells"] == 2, diffed
assert diffed["amount_diffs"] == 1 and diffed["amount_total_abs_diff"] == 5.0, diffed

print("\n--- examples/out/merged.csv ---")
with open(os.path.join(OUT, "merged.csv"), encoding="utf-8-sig") as f:
    sys.stdout.write(f.read())

print("--- examples/out/diff-report.csv ---")
with open(os.path.join(OUT, "diff-report.csv"), encoding="utf-8-sig") as f:
    sys.stdout.write(f.read())

print("--- examples/out/dirty.cleaned.xlsx (read back) ---")
from openpyxl import load_workbook  # noqa: E402

wb = load_workbook(os.path.join(OUT, "dirty.cleaned.xlsx"), data_only=True)
for ws in wb.worksheets:
    print(f"sheet {ws.title}:")
    for row in ws.iter_rows(values_only=True):
        print("  ", [repr(v) for v in row])

def expect_error(method, params, needle):
    global next_id
    next_id += 1
    msg = {"jsonrpc": "2.0", "id": next_id, "method": method, "params": params}
    proc.stdin.write(json.dumps(msg) + "\n")
    proc.stdin.flush()
    reply = json.loads(proc.stdout.readline())
    print(f"\n>>> {method} (expected error)  id={next_id}")
    print(json.dumps(reply, ensure_ascii=False, indent=2))
    assert "error" in reply and needle in reply["error"]["message"], reply


expect_error("tools/call", {"name": "nope", "arguments": {}}, "unknown tool")
expect_error("tools/call",
             {"name": "merge_csv", "arguments": {"paths": [os.path.join(EX, "merge", "inbox", "01-january.csv")],
                                                 "out": os.path.join(OUT, "x.csv"), "key": "Nope"}},
             "key column 'Nope' not found")
expect_error("tools/call",
             {"name": "clean_xlsx", "arguments": {"path": os.path.join(EX, "diff", "left.csv"),
                                                  "out": os.path.join(OUT, "x.xlsx")}},
             "accepts .xlsx only")

print("\nSELFCHECK PASS: 3/3 tools returned the expected numbers; 3/3 bad calls returned JSON-RPC errors.")
proc.stdin.close()
proc.wait(timeout=10)
err = proc.stderr.read()
if err:
    print("stderr:", err)
