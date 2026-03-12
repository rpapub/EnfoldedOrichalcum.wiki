# Maintaining the Add-in

## Repository Structure

Everything is served from the `docs/` directory on the `development` branch via GitHub Pages. There is no build step and no bundler — plain HTML, CSS, and JavaScript.

```
docs/
├── manifest.xml          # Office add-in manifest
├── taskpane.html         # Task pane UI
├── taskpane.js           # Task pane logic + Graph writes
├── auth-dialog.html      # PKCE OAuth2 dialog (runs in real browser)
└── assets/               # Icons and styles
scripts/
└── triage.py             # Python CLI for reading back tagged messages
tests/
├── test_manifest.py      # Offline manifest validation (lxml)
└── test_ui.py            # Playwright UI tests (live GitHub Pages)
```

## Key `just` Commands

```bash
just install        # uv sync --group test && playwright install chromium
just validate       # npx office-addin-manifest validate docs/manifest.xml
just test           # uv run pytest
just test-manifest  # uv run pytest tests/test_manifest.py -v   (no network)
just test-ui        # uv run pytest tests/test_ui.py -v          (hits live Pages)
just triage         # interactive email triage CLI (opens Firefox for auth)
just check <id>     # read back extension data for a given message ID
```

## Deploy Cycle

1. Push to `development` branch.
2. GitHub Pages rebuilds in ~1–2 minutes.
3. UI tests (`test_ui.py`) hit the live deployed URL — they may fail immediately after a push until Pages finishes.

## Manifest vs. JS/HTML Changes

| Change type | What to do in Outlook |
|---|---|
| `manifest.xml` edited | Remove the add-in and re-add it — a task pane refresh is not sufficient |
| `taskpane.js` / `auth-dialog.html` edited | Hard-refresh the task pane (Ctrl+Shift+R or equivalent) |

## Constants That Must Stay in Sync

These values appear in multiple files and must always match:

| Constant | Files | Value |
|---|---|---|
| `CLIENT_ID` | `taskpane.js`, `auth-dialog.html`, `scripts/triage.py` | `f28629c6-2f87-4afc-a6ff-1cbbd50166af` |
| `EXTENSION_NAME` | `taskpane.js`, `auth-dialog.html`, `scripts/triage.py` | `net.cprima.rpapub.EnfoldedOrichalcum` |
| `REDIRECT_URI` | `auth-dialog.html` | `https://rpapub.github.io/EnfoldedOrichalcum/auth-dialog.html` |

## Auth Architecture (non-obvious)

Outlook task panes run inside Edge WebView2 with Tracking Prevention enabled, which **blocks MSAL's CDN**. There is no MSAL in the task pane. Authentication is delegated to `docs/auth-dialog.html`, which runs in a real browser window opened via `Office.context.ui.displayDialogAsync`. It implements a pure PKCE OAuth2 flow using only the Web Crypto API and `fetch`. The dialog sends the token back via `Office.context.ui.messageParent`.

## Message ID Conversion

`Office.context.mailbox.item.itemId` returns an EWS-format ID (contains literal `/`). It must be converted before passing to Graph:

```javascript
const restId = Office.context.mailbox.convertToRestId(
  Office.context.mailbox.item.itemId,
  Office.MailboxEnums.RestVersion.v2_0
);
```

`translateExchangeIds` returns 403 for personal MSA accounts — do not use it.

## Test Suite

- **`test_manifest.py`** — parses `docs/manifest.xml` with lxml, checks structure, validates `bt:Image` uses lowercase `size` attribute, verifies `EXTENSION_NAME` and `CLIENT_ID` in `taskpane.js`. No network required.
- **`test_ui.py`** — Playwright against the live `https://rpapub.github.io/EnfoldedOrichalcum` URL. Requires GitHub Pages to be deployed and up to date.

## Manifest Gotchas

- `bt:Image` inside `<Icon>` requires `size` (lowercase) — the Office validator rejects `Size`.
- `xmlns:bt` must be redeclared on `<VersionOverrides>` even though it appears on the root element.
- `<AppDomains>` must include `login.microsoftonline.com` and `graph.microsoft.com`.
