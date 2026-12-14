# MCP Registry listing for excel-csv-mcp

The bundle is published as a GitHub Release asset:

- Release: <https://github.com/ljm2002cn/excel-csv-mcp/releases/tag/v1.0.0>
- Asset: `excel-csv-mcp-1.0.0.mcpb` (13,824 bytes)
- SHA-256: `ef6c6bcc90ebf0c0b41d2ecc94bd5eecac2b4572a5fa0790bd1d3da9662b803d`

The asset URL contains "mcp" both in the repository name (`excel-csv-mcp`) and in the `.mcpb` extension, which satisfies the MCP Registry MCPB verification rule.

## server.json template

Fill this in and run `mcp-publisher validate` + `mcp-publisher login github` + `mcp-publisher publish` **only after the owner authorizes publishing** (same gate as the PyPI upload: account/token/2FA is the owner's action, not the agent's).

```json
{
  "$schema": "https://static.modelcontextprotocol.io/schemas/2025-12-11/server.schema.json",
  "name": "io.github.ljm2002cn/excel-csv-mcp",
  "title": "Excel/CSV Toolkit",
  "description": "Local MCP server: merge CSV, clean XLSX, reconcile tables by ID.",
  "repository": {
    "url": "https://github.com/ljm2002cn/excel-csv-mcp",
    "source": "github"
  },
  "version": "1.0.0",
  "packages": [
    {
      "registryType": "mcpb",
      "identifier": "https://github.com/ljm2002cn/excel-csv-mcp/releases/download/v1.0.0/excel-csv-mcp-1.0.0.mcpb",
      "fileSha256": "ef6c6bcc90ebf0c0b41d2ecc94bd5eecac2b4572a5fa0790bd1d3da9662b803d",
      "transport": {
        "type": "stdio"
      }
    }
  ]
}
```

## Why MCPB instead of PyPI

MCPB installs from a release asset — no PyPI account, no API token, no 2FA. Claude Desktop (and other MCPB-capable clients) can open the `.mcpb` file directly. The PyPI route stays blocked on the owner's hCaptcha; this route is account-free.

## Rebuilding

```bash
cd /path/to/excel-csv-mcp
npx -y @anthropic-ai/mcpb validate manifest.json
npx -y @anthropic-ai/mcpb pack . excel-csv-mcp-<version>.mcpb
openssl dgst -sha256 excel-csv-mcp-<version>.mcpb
```

New version: bump `version` in `manifest.json` and `pyproject.toml`, rebuild, create a new release tag, update the SHA-256 here and in the release notes.

Note: `.mcpb` is a ZIP; `mcpb pack` excludes `.git`, `__pycache__`, `node_modules/.cache`, `.DS_Store` automatically. The bundle contains `manifest.json`, `pyproject.toml`, `README.md`, `LICENSE` and the `excel_csv_mcp/` package (9 files, 33,983 bytes uncompressed). At runtime the manifest launches `uvx --from git+https://github.com/ljm2002cn/excel-csv-mcp excel-csv-mcp`, so it tracks the repository.
