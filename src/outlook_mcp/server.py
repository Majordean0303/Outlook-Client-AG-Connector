"""Stdio MCP server exposing local Classic Outlook tools to Antigravity."""

from __future__ import annotations

from typing import Any

from mcp.server.mcpserver import MCPServer

from outlook_mcp.com_worker import ComWorker
from outlook_mcp.outlook_client import OutlookClient

mcp = MCPServer("outlook-local")
_worker = ComWorker()
_client = OutlookClient()


@mcp.tool()
def list_folders(max_depth: int = 3) -> list[dict[str, Any]]:
    """List local Outlook mail folders with total and unread item counts."""
    return _worker.run(_client.list_folders, max_depth=max_depth)


@mcp.tool()
def get_recent_emails(
    folder: str = "inbox",
    limit: int = 20,
    unread_only: bool = False,
) -> list[dict[str, Any]]:
    """Fetch recent emails from a local Outlook folder (e.g. 'inbox', 'sent', 'drafts')."""
    return _worker.run(
        _client.get_recent_emails,
        folder=folder,
        limit=limit,
        unread_only=unread_only,
    )


@mcp.tool()
def search_emails(
    query: str = "",
    sender: str = "",
    subject: str = "",
    days_back: int = 30,
    folder: str = "inbox",
    limit: int = 25,
) -> list[dict[str, Any]]:
    """Search local Outlook emails by keyword, sender, subject, and recency."""
    return _worker.run(
        _client.search_emails,
        query=query,
        sender=sender,
        subject=subject,
        days_back=days_back,
        folder=folder,
        limit=limit,
    )


@mcp.tool()
def get_email_body(entry_id: str, include_html: bool = False) -> dict[str, Any]:
    """Read the full headers, body, and attachment metadata for a specific email EntryID."""
    return _worker.run(
        _client.get_email_body,
        entry_id=entry_id,
        include_html=include_html,
    )


@mcp.tool()
def save_attachments(entry_id: str, dest_dir: str) -> list[dict[str, Any]]:
    """Save all attachments from an email EntryID into a local directory."""
    return _worker.run(_client.save_attachments, entry_id=entry_id, dest_dir=dest_dir)


@mcp.tool()
def mark_as_read(entry_id: str, read: bool = True) -> dict[str, Any]:
    """Mark an email EntryID as read (True) or unread (False)."""
    return _worker.run(_client.mark_as_read, entry_id=entry_id, read=read)


@mcp.tool()
def create_draft(
    to: str,
    subject: str,
    body: str,
    cc: str = "",
    bcc: str = "",
    html: bool = False,
    attachments: list[str] | None = None,
) -> dict[str, Any]:
    """Create and save an email draft in Outlook Drafts without sending it."""
    return _worker.run(
        _client.create_draft,
        to=to,
        subject=subject,
        body=body,
        cc=cc,
        bcc=bcc,
        html=html,
        attachments=attachments,
    )


@mcp.tool()
def reply_draft(
    entry_id: str,
    body: str,
    reply_all: bool = False,
) -> dict[str, Any]:
    """Create a reply or reply-all draft for an existing email EntryID."""
    return _worker.run(
        _client.reply_draft,
        entry_id=entry_id,
        body=body,
        reply_all=reply_all,
    )


@mcp.tool()
def send_email(
    to: str,
    subject: str,
    body: str,
    cc: str = "",
    bcc: str = "",
    html: bool = False,
    attachments: list[str] | None = None,
    confirm_send: bool = False,
) -> dict[str, Any]:
    """Send an email through Classic Outlook. Requires confirm_send=True."""
    return _worker.run(
        _client.send_email,
        to=to,
        subject=subject,
        body=body,
        cc=cc,
        bcc=bcc,
        html=html,
        attachments=attachments,
        confirm_send=confirm_send,
    )


def main() -> None:
    """Run the local Outlook MCP server over stdio."""
    mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
