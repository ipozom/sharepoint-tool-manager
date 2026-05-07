# sharepoint-tool-manager

Python runners for pulling Excel workbooks from SharePoint and processing them locally.

## Current scope

The first implementation supports three workflows:

1. Download an Excel workbook from SharePoint or OneDrive using Microsoft Graph.
2. Validate workbook structure against a simple contract.
3. Extract rows from a worksheet into JSON.
4. Compare two workbook snapshots and emit added, removed, and changed rows.

The code is organized so workbook download, authentication, and parsing stay centralized and can be reused by future runners.

## Quick start

```bash
python -m venv .venv
source .venv/bin/activate
pip install -e .[dev]
python -m sharepoint_tool_manager --help
```

## Authentication

Two auth modes are supported.

### Device code

Use this for local manual execution.

Required environment variables:

```bash
export SPTM_AUTH_MODE=device-code
export SPTM_TENANT_ID=<tenant-id>
export SPTM_CLIENT_ID=<app-client-id>
```

### Client credentials

Use this when you need unattended execution.

Required environment variables:

```bash
export SPTM_AUTH_MODE=client-secret
export SPTM_TENANT_ID=<tenant-id>
export SPTM_CLIENT_ID=<app-client-id>
export SPTM_CLIENT_SECRET=<client-secret>
```

## Commands

### Fetch workbook

```bash
python -m sharepoint_tool_manager fetch \
  --site-host contoso.sharepoint.com \
  --site-path /sites/Finance \
  --drive-id <drive-id> \
  --item-path "Shared Documents/reporting/source.xlsx" \
  --output downloads/source.xlsx
```

If you already have the Excel share URL, you can fetch directly from that link instead of discovering `drive_id` and `item_path`.

```bash
python -m sharepoint_tool_manager fetch \
  --share-url "https://solucionesnetready-my.sharepoint.com/:x:/r/personal/ipozo_netreadysolutions_com/_layouts/15/Doc2.aspx?action=editNew&sourcedoc=%7Bffb6b311-f001-401d-803c-bac06531ee77%7D&wdExp=TEAMS-TREATMENT&web=1" \
  --output downloads/source.xlsx
```

### Validate workbook

```bash
python -m sharepoint_tool_manager validate \
  --workbook downloads/source.xlsx \
  --contract sample-contract.json
```

The contract format is:

```json
{
  "worksheets": [
    {
      "name": "Sheet1",
      "headers": ["Id", "Name", "Status"]
    }
  ]
}
```

### Extract worksheet rows

```bash
python -m sharepoint_tool_manager extract \
  --workbook downloads/source.xlsx \
  --worksheet Sheet1 \
  --output output.json
```

### Run a named runner from config

Store repeatable runner definitions in a JSON file and execute them by name.

```json
{
  "runners": {
    "fetch-source": {
      "command": "fetch",
      "share_url": "https://solucionesnetready-my.sharepoint.com/:x:/r/personal/ipozo_netreadysolutions_com/_layouts/15/Doc2.aspx?action=editNew&sourcedoc=%7Bffb6b311-f001-401d-803c-bac06531ee77%7D&wdExp=TEAMS-TREATMENT&web=1",
      "output": "downloads/source.xlsx"
    },
    "validate-source": {
      "command": "validate",
      "workbook": "downloads/source.xlsx",
      "contract": "sample-contract.json"
    },
    "extract-source": {
      "command": "extract",
      "workbook": "downloads/source.xlsx",
      "worksheet": "Sheet1",
      "output": "artifacts/source.json"
    }
  }
}
```

Run one of the configured runners:

```bash
python -m sharepoint_tool_manager run \
  --config runners.json \
  --runner extract-source
```

Relative paths inside the runner config are resolved from the config file location.

For your OneDrive-style link, using `share_url` is the correct option. The older `site_host` and `site_path` values that can be inferred from the same URL would be:

```json
{
  "site_host": "solucionesnetready-my.sharepoint.com",
  "site_path": "/personal/ipozo_netreadysolutions_com"
}
```

But `drive_id` and `item_path` cannot be recovered reliably from that web URL alone, which is why `share_url` is the better fetch configuration.

### Compare workbook snapshots

```bash
python -m sharepoint_tool_manager compare \
  --before-workbook snapshots/source-previous.xlsx \
  --after-workbook downloads/source.xlsx \
  --worksheet Sheet1 \
  --key-column Id \
  --output artifacts/source-diff.json
```

The comparison output includes `added`, `removed`, and `changed` rows. Each changed row includes the key value plus the before and after record payloads.

## Next implementation steps

1. Add cached downloads and snapshot comparison.
2. Add typed dataset adapters for workbook-specific business rules.
3. Add secrets and tenant settings support through a project-level environment file.
