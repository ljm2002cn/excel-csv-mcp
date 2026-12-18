# excel-csv-mcp

[![Indexed on TensorBlock MCP Index](https://mcp-index.tensorblock.co/v1/servers/github-ljm2002cn-excel-csv-mcp-5a71d073/badge.svg)](https://www.tensorblock.co/mcp/servers/github-ljm2002cn-excel-csv-mcp-5a71d073)

<!-- mcp-name: io.github.ljm2002cn/excel-csv-mcp -->

A local MCP server (stdio) that gives your AI assistant three spreadsheet cleanup tools it can call on real files on your machine: merge CSVs, clean an XLSX, reconcile two tables by ID. Nothing is uploaded.

No pandas. The server is Python standard library plus `openpyxl`.

**Listed in the official MCP Registry** — `io.github.ljm2002cn/excel-csv-mcp`

[![Glama quality score](https://glama.ai/mcp/servers/ljm2002cn/excel-csv-mcp/badges/score.svg)](https://glama.ai/mcp/servers/ljm2002cn/excel-csv-mcp)
[Official MCP Registry](https://registry.modelcontextprotocol.io/v0/servers?search=excel-csv-mcp) · [One-click install bundle (.mcpb)](https://github.com/ljm2002cn/excel-csv-mcp/releases/download/v1.0.0/excel-csv-mcp-1.0.0.mcpb) · [Landing page](https://ljm2002cn.github.io/excel-csv-mcp/)

## Run it without installing anything (straight from git)

This package is not on PyPI yet, so point `uvx` or `pipx` at the repository instead:

```bash
# uv — https://docs.astral.sh/uv/
uvx --from git+https://github.com/ljm2002cn/excel-csv-mcp excel-csv-mcp

# pipx — https://pipx.pypa.io/
pipx run --spec git+https://github.com/ljm2002cn/excel-csv-mcp excel-csv-mcp
```

Either command builds the package in an isolated environment and starts the stdio server, so expect no output until you write a JSON-RPC line on stdin (logs go to stderr, Ctrl-C to stop). Both were run against this repository before this section was written: `initialize` and `tools/list` came back with all three tools, and a `tools/call` of `merge_csv` on `examples/merge/inbox/` returned `rows_in: 8`, `duplicates_removed: 1`, `rows_out: 7`, columns `Order ID, Customer, Amount, Country, Tax`.

To point Claude Desktop or Cursor at the git install instead of a clone, use `uvx` as the command:

```json
{
  "mcpServers": {
    "excel-csv": {
      "command": "uvx",
      "args": ["--from", "git+https://github.com/ljm2002cn/excel-csv-mcp", "excel-csv-mcp"]
    }
  }
}
```

## 30-second install

```bash
git clone https://github.com/ljm2002cn/excel-csv-mcp.git
cd excel-csv-mcp
pip install openpyxl            # only dependency
python3 -m excel_csv_mcp        # starts the stdio server (Ctrl-C to stop)
```

Add it to Claude Desktop (`~/Library/Application Support/Claude/claude_desktop_config.json` on macOS; `%APPDATA%\Claude\claude_desktop_config.json` on Windows):

```json
{
  "mcpServers": {
    "excel-csv": {
      "command": "python3",
      "args": ["-m", "excel_csv_mcp"],
      "cwd": "/absolute/path/to/excel-csv-mcp"
    }
  }
}
```

Cursor uses the same block in `~/.cursor/mcp.json` (or `.cursor/mcp.json` for one project). Restart the app after saving.

## Tools

### `merge_csv`

Input: `paths` (array of local CSV paths), `out` (path to write), optional `key` (dedupe column), optional `keep_last` (default false).
Output: row counts per file, `rows_in`, `duplicates_removed`, `rows_out`, column order, absolute `out` path. The merged CSV aligns columns by header name and appends a `source_file` column.

Bundled example (`examples/merge/inbox/`, fictional data):

```
3 files (3 / 3 / 2 rows) -> 1 duplicate Order ID removed -> 7 rows, 5 columns
columns: Order ID, Customer, Amount, Country, Tax
```

### `clean_xlsx`

Input: `path` (input .xlsx), `out` (new copy; input untouched), optional `date_columns`, optional `number_columns`.
Output: per-sheet summary of `cells_trimmed`, `dates_normalized`, `ambiguous_dates_left`, `numbers_converted`.

What it does: trims spaces and invisible characters (U+00A0 non-breaking space, zero-width characters), rewrites text dates as `YYYY-MM-DD` (understands `2026/1/5`, `13.01.2026`, `2026年2月1日`, ISO), and converts text-stored numbers to real numbers. Identifier columns (`ID`, `Order ID`, `customer_id`) are never auto-converted. Dates like `01/05/2026` that could be Jan 5 or May 1 are left as-is and counted, not guessed.

Bundled example (`examples/clean/dirty.xlsx`, two sheets):

```
cells_trimmed: 9   dates_normalized: 5   numbers_converted: 8   ambiguous_dates_left: 1
Orders:  6 rows, 8 trimmed, 5 dates, 6 numbers
Summary: 2 rows, 1 trimmed, 2 numbers
```

### `diff_tables`

Input: `left`, `right` (CSV or XLSX), `key` (ID column), optional `amount_column`, optional `out` (diff report CSV).
Output: `matched`, `only_in_left`, `only_in_right`, `changed_cells` with samples, `amount_diffs`, `amount_total_abs_diff`, and (if `out` given) a report with columns `key, status, column, left_value, right_value`. Rows are matched by key, not position; duplicate keys keep the first row and are counted.

Bundled example (`examples/diff/`):

```
matched: 3   only_in_left: 1 (1008)   only_in_right: 1 (1009)
changed_cells: 2   1001 Amount 120.00 -> 125.00 | 1002 Country US -> CA
amount_diffs: 1    total abs difference: 5.0
```

Three prompts you can paste into Claude/Cursor once the server is connected (paths point at this repo's examples):

1. `Call merge_csv with paths ["examples/merge/inbox/01-january.csv", "examples/merge/inbox/02-february.csv", "examples/merge/inbox/03-march.csv"], key "Order ID", out "examples/out/merged.csv". Tell me rows in, duplicates removed, rows out.`
2. `Call clean_xlsx on examples/clean/dirty.xlsx, write examples/out/dirty.cleaned.xlsx, then report how many cells were trimmed, dates normalized and numbers converted, and which date was left ambiguous.`
3. `Call diff_tables on examples/diff/left.csv and examples/diff/right.csv with key "Order ID" and amount_column "Amount", write the report to examples/out/diff-report.csv, and summarize the amount difference.`

Reproduce all of the above:

```bash
python3 examples/make_samples.py      # rebuilds the example inputs
python3 tests/selfcheck_client.py     # speaks MCP to the server and runs all three tools
```

## Limits (read this)

- **No OCR and no PDF.** `.xlsx` and `.csv` only; save `.xls` as `.xlsx` first. No `.xlsm` macros.
- **No cloud and no uploads.** Every tool only reads and writes paths on the machine running the server. There is no API key, no network call.
- **Formatting is not preserved in general.** `openpyxl` keeps cell values, number formats set by `clean_xlsx`, and most column widths, but charts, images, pivot tables, macros and conditional formatting are out of scope.
- **Dates are not guessed.** Two-digit-day/month formats with both parts ≤ 12 are reported as ambiguous and left unchanged.
- **`clean_xlsx` works on the first row of each sheet as the header.** Sheets without a header row are skipped and listed in the summary.
- **Fully blank rows are dropped by `merge_csv`.** `diff_tables` ignores rows with an empty key.

## Ready-made versions

If you would rather run the same cleanup as a packaged tool instead of wiring up an MCP server:

- [Python CSV Batch Cleanup](https://liujimmy4.gumroad.com/l/python-csv-batch-cleanup) — double-click cleaner for Windows and Mac: many CSVs into one table plus a change log.
- [Spreadsheet Automation Bundle](https://liujimmy4.gumroad.com/l/spreadsheet-automation-bundle) — that cleaner plus a Google Sheets Apps Script report and importable n8n workflows.

These are paid downloads; this repository is free and MIT.

## Directory Listings

Landing page (same content, search-engine friendly): <https://ljm2002cn.github.io/excel-csv-mcp/>

<a href="https://glama.ai/mcp/servers/ljm2002cn/excel-csv-mcp"><img width="380" height="200" src="https://glama.ai/mcp/servers/ljm2002cn/excel-csv-mcp/badge" alt="excel-csv-mcp MCP server" /></a>

Listed on [Glama](https://glama.ai/mcp/servers/ljm2002cn/excel-csv-mcp): browse the tools, units and inputs in the [schema view](https://glama.ai/mcp/servers/ljm2002cn/excel-csv-mcp/schema), or [test the server online in the MCP Inspector](https://glama.ai/mcp/inspector) without installing anything.

- Listed on [mcpservers.org](https://mcpservers.org/) (pending review) and [chatmcp/mcpso#9753](https://github.com/chatmcp/mcpso/issues/9753)

## Related tools

Same cleanup, in a browser tab — no install:

- [Excel merge tool](https://ljm2002cn.github.io/ocl12-pages/excel-tool.html) — merge two CSVs in the browser.
- [dedupe-csv](https://ljm2002cn.github.io/automation-packs/dedupe-csv.html) — remove duplicate rows by key.
- [csv-merge](https://ljm2002cn.github.io/automation-packs/csv-merge.html) — merge many CSVs, columns aligned by header.
- [csv-diff](https://ljm2002cn.github.io/automation-packs/csv-diff.html) — diff two CSVs by key column.

More packaged versions: [liujimmy4.gumroad.com](https://liujimmy4.gumroad.com).

## License

MIT — see [LICENSE](LICENSE). Example data is fictional.
