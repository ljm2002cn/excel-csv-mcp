# Publishing excel-csv-mcp — runbook

**Status: NOT published.** PyPI registration is gated by hCaptcha, and an upload needs an account, an API token and 2FA. All three steps below require explicit owner approval; an agent must not create the account, generate the token, or run the upload on its own.

What is ready today:

- `pyproject.toml` has full metadata (README as long description, license expression `MIT` + `LICENSE` file, authors, keywords, classifiers, project URLs).
- The README carries the MCP Registry ownership marker as a hidden comment: `<!-- mcp-name: io.github.ljm2002cn/excel-csv-mcp -->`.
- `python -m build` + `twine check` were run locally on 2026-12-14: sdist and wheel built, both `PASSED`.

---

## Step 1 — Build the artifacts

From the repository root:

```bash
python3 -m venv .venv
.venv/bin/pip install build twine
.venv/bin/python -m build
.venv/bin/twine check dist/*
```

Expected: `dist/excel_csv_mcp-1.0.0.tar.gz` and `dist/excel_csv_mcp-1.0.0-py3-none-any.whl`, both `PASSED`. Do not continue if `twine check` fails.

## Step 2 — Upload to PyPI

Prerequisite (owner action, not the agent's): a PyPI account with 2FA enabled, and an API token scoped to this project created at <https://pypi.org/manage/account/token/>.

```bash
TWINE_USERNAME=__token__ TWINE_PASSWORD=<pypi-api-token> .venv/bin/twine upload dist/*
```

Verify:

- Page: <https://pypi.org/project/excel-csv-mcp/> returns the project page (not "not found").
- Install works in a clean environment: `uvx excel-csv-mcp` then send `{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2025-06-18","capabilities":{},"clientInfo":{"name":"probe","version":"0"}}}` on stdin.
- If a version was already uploaded and needs replacing: PyPI does not allow re-uploading the same version — bump `version` in `pyproject.toml` and rebuild.

## Step 3 — Submit to the Official MCP Registry

Prerequisites: the package is live in Step 2 (the registry only stores metadata and verifies ownership against the published package), and the owner authorizes GitHub device login.

Ownership verification: the registry checks the published README for `mcp-name: <server name>`. Our README already contains `<!-- mcp-name: io.github.ljm2002cn/excel-csv-mcp -->`, and because `pyproject.toml` embeds the README as the long description, this marker ships inside the 1.0.0 sdist/wheel automatically. It must match `name` in `server.json` exactly.

Create `server.json` in the repository root (or run `mcp-publisher init` and edit):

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
      "registryType": "pypi",
      "identifier": "excel-csv-mcp",
      "version": "1.0.0",
      "transport": {
        "type": "stdio"
      }
    }
  ]
}
```

Then:

```bash
brew install mcp-publisher     # or the pre-built binary from the registry releases page
mcp-publisher validate
mcp-publisher login github     # device flow: owner authorizes in a browser
mcp-publisher publish
```

Verify:

```bash
curl "https://registry.modelcontextprotocol.io/v0.1/servers?search=io.github.ljm2002cn/excel-csv-mcp"
```

The JSON should list the server with `name: io.github.ljm2002cn/excel-csv-mcp`.

Note: with GitHub authentication the name must start with `io.github.ljm2002cn/`; a different prefix requires DNS/HTTP namespace verification.

## mcp-get — closed

The mcp-get listing route is dead: the repository README states *"This project is no longer maintained and does not accept new issues or pull requests"* (checked 2026-12-14). Its own docs also expect an npm/uvx-installable package and a PR into `packages/`, which cannot happen on an archived repo. Do not submit there unless the project is revived.

## Reference

- Publisher user guide: <https://github.com/modelcontextprotocol/registry/blob/main/docs/modelcontextprotocol-io/quickstart.mdx>
- Package types (PyPI section): <https://github.com/modelcontextprotocol/registry/blob/main/docs/modelcontextprotocol-io/package-types.mdx>
