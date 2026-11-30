# Outlook Client AG Connector

A local **Stdio MCP (Model Context Protocol) server** that connects **Antigravity** directly to the **Classic Outlook** desktop client on Windows via **COM Automation (`Outlook.Application` / MAPI)** — without Microsoft 365 cloud OAuth, Azure app registrations, or Graph API tokens.

## Features

- **100% Local & Offline-Capable:** Reads directly from your local Outlook `.ost` / `.pst` profile via COM.
- **Dedicated STA COM Thread:** All `win32com` calls run on a single dedicated worker thread with `pythoncom.CoInitialize()` / `CoUninitialize()` to prevent async apartment-threading errors.
- **Safe by Default:** Drafting (`create_draft`, `reply_draft`) is separated from sending (`send_email`), and `send_email` explicitly requires `confirm_send=True`.
- **Attachment Safety:** `save_attachments` sanitizes filenames against path traversal and handles filename collisions automatically.

## Prerequisites

- **Windows** with **Classic Outlook** (Win32 desktop app) installed and signed in.
  > **Note:** **New Outlook for Windows (`olk.exe`)** is a WebView2/cloud app and does **not** expose a local COM/MAPI interface. Switch the toggle in Outlook back to **Classic Outlook** to use this connector.
- **Python 3.11+** and **[uv](https://docs.astral.sh/uv/)**

## Installation

```powershell
uv sync
```

Run tests:

```powershell
uv run pytest
```

## Connect to Antigravity

Add the following entry to your global Antigravity MCP config at `%USERPROFILE%\.gemini\config\mcp_config.json` (see [`mcp_config.example.json`](./mcp_config.example.json)):

```json
{
  "mcpServers": {
    "outlook-local": {
      "command": "uv",
      "args": [
        "run",
        "--directory",
        "C:/Users/Yash Nalawde/OneDrive - M s Conventus Technologies Pvt. Ltd/Documents/GitHub/Outlook Client AG Connector",
        "outlook-mcp"
      ]
    }
  }
}
```

Then in Antigravity, open **Additional Options (`...`) → MCP Servers** to verify `outlook-local` is connected and its tools are discovered.

## Available MCP Tools

| Tool | Description |
| :--- | :--- |
| `list_folders` | List local Outlook mail folders with total and unread counts. |
| `get_recent_emails` | Fetch recent emails from a folder (`inbox`, `sent`, `drafts`, or a custom path). |
| `search_emails` | Search emails by keyword, sender, subject, and `days_back`. |
| `get_email_body` | Read full headers, plain-text body, optional HTML body, and attachment metadata. |
| `save_attachments` | Save all attachments from an email `entry_id` into a local directory. |
| `mark_as_read` | Mark an email as read or unread. |
| `create_draft` | Create and save a draft in Outlook Drafts without sending. |
| `reply_draft` | Create a reply or reply-all draft for an existing email. |
| `send_email` | Send an email via Classic Outlook (requires `confirm_send=True`). |

## Troubleshooting

- **Outlook "Programmatic Access" popup:** If Windows Defender / antivirus status is not recognized as healthy in **Outlook → File → Options → Trust Center → Trust Center Settings → Programmatic Access**, Outlook may prompt for confirmation when scripts read or send mail.
- **COM connection error:** Make sure Classic Outlook is installed and has been opened at least once with your mail profile configured.
