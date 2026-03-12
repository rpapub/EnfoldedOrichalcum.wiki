# Using the Add-in

EnfoldedOrichalcum is an Outlook task pane add-in that lets you tag email messages with structured triage metadata — reference number, category, priority, owner, notes, country, year, and quarter. The data is saved as a Graph open extension on the message and can be read back via the Microsoft Graph API.

## Requirements

- A **Microsoft account** — either a personal `@outlook.com` / `@hotmail.com` account or a Microsoft 365 work/school account.
- Gmail, Yahoo, and other non-Microsoft email providers are **not supported**.

## Installing the Add-in

### Option A — Paste the manifest URL (recommended)

1. Open [Outlook on the web](https://outlook.live.com) or the Outlook desktop app.
2. Go to **Get Add-ins** (the puzzle-piece icon or via **File → Manage Add-ins**).
3. Choose **My add-ins → Add a custom add-in → Add from URL**.
4. Paste the manifest URL:
   ```
   https://rpapub.github.io/EnfoldedOrichalcum/manifest.xml
   ```
5. Confirm the security prompt. The add-in will appear in the task pane when you open a message.

### Option B — Download the manifest

1. Download [manifest.xml](https://rpapub.github.io/EnfoldedOrichalcum/manifest.xml).
2. In Outlook on the web: **Get Add-ins → My add-ins → Add a custom add-in → Add from file**.
3. Select the downloaded file and confirm.

> **Note:** After installing or updating the manifest, you must **remove and re-add** the add-in for changes to take effect. A task pane refresh is not sufficient.

## First Use

When you open the task pane for the first time, a sign-in popup appears. This is a standard Microsoft OAuth2 flow. After you sign in, the token is cached for approximately one hour — you will not be prompted again until it expires.

## The Triage Fields

| Field | Description |
|---|---|
| Reference | Free-text reference number or ticket ID |
| Category | Triage category label |
| Priority | Priority level |
| Owner | Person or team responsible |
| Notes | Free-text notes |
| Country | ISO alpha-3 country code (e.g. `DEU`, `USA`) |
| Year | Four-digit year |
| Quarter | Quarter (1–4) |

## What Happens When You Save

Clicking **Save** writes all field values as a `microsoft.graph.openTypeExtension` named `net.cprima.rpapub.EnfoldedOrichalcum` on the current message. If an extension already exists on the message, it is updated. The data is readable via the Microsoft Graph API using `$expand=extensions`.
