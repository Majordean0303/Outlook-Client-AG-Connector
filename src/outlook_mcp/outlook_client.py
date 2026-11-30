"""Local Classic Outlook COM/MAPI client wrapper."""

from __future__ import annotations

from datetime import datetime, timedelta
from pathlib import Path
import re
from typing import Any, Callable

OL_MAIL_ITEM = 0
OL_CLASS_MAIL = 43

DEFAULT_FOLDERS: dict[str, int] = {
    "deleted": 3,
    "deleted items": 3,
    "trash": 3,
    "outbox": 4,
    "sent": 5,
    "sent items": 5,
    "inbox": 6,
    "drafts": 16,
    "junk": 23,
    "junk email": 23,
    "spam": 23,
}


def _default_outlook_factory() -> Any:
    """Connect to the local Classic Outlook COM Automation server."""
    try:
        import win32com.client  # type: ignore[import-untyped]
    except ImportError as exc:
        raise RuntimeError(
            "pywin32 is required on Windows to connect to Classic Outlook."
        ) from exc

    try:
        return win32com.client.Dispatch("Outlook.Application")
    except Exception as exc:
        raise RuntimeError(
            "Failed to connect to Classic Outlook via COM. "
            "Ensure Classic Outlook (not New Outlook olk.exe) is installed and configured."
        ) from exc


def _safe_str(value: Any, default: str = "") -> str:
    if value is None:
        return default
    return str(value)


def _format_received_time(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.isoformat()
    # pywintypes.datetime exposes isoformat() or strftime()
    isoformat = getattr(value, "isoformat", None)
    if callable(isoformat):
        return str(isoformat())
    return str(value)


def _to_naive_datetime(value: Any) -> datetime | None:
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.replace(tzinfo=None)
    # pywintypes.datetime has year, month, day, hour, minute, second
    try:
        return datetime(
            int(value.year),
            int(value.month),
            int(value.day),
            int(value.hour),
            int(value.minute),
            int(value.second),
        )
    except Exception:
        return None


def _sanitize_filename(filename: str) -> str:
    name = Path(filename).name.strip()
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name)
    return name or "attachment"


def _unique_path(directory: Path, filename: str) -> Path:
    candidate = directory / filename
    if not candidate.exists():
        return candidate
    stem = candidate.stem
    suffix = candidate.suffix
    counter = 1
    while True:
        alt = directory / f"{stem} ({counter}){suffix}"
        if not alt.exists():
            return alt
        counter += 1


def _mail_summary(item: Any) -> dict[str, Any]:
    body = _safe_str(getattr(item, "Body", ""))
    preview = " ".join(body.split())[:200]
    attachments = getattr(item, "Attachments", None)
    att_count = int(getattr(attachments, "Count", 0) or 0)
    return {
        "entry_id": _safe_str(getattr(item, "EntryID", "")),
        "subject": _safe_str(getattr(item, "Subject", "")),
        "sender_name": _safe_str(getattr(item, "SenderName", "")),
        "sender_email": _safe_str(getattr(item, "SenderEmailAddress", "")),
        "received_time": _format_received_time(getattr(item, "ReceivedTime", None)),
        "unread": bool(getattr(item, "UnRead", False)),
        "has_attachments": att_count > 0,
        "attachment_count": att_count,
        "preview": preview,
    }


class OutlookClient:
    """High-level operations over Classic Outlook MAPI folders and mail items."""

    def __init__(
        self,
        outlook_factory: Callable[[], Any] | None = None,
    ) -> None:
        self._outlook_factory = outlook_factory or _default_outlook_factory

    def _connect(self) -> tuple[Any, Any]:
        app = self._outlook_factory()
        namespace = app.GetNamespace("MAPI")
        return app, namespace

    def _resolve_folder(self, namespace: Any, folder: str) -> Any:
        key = (folder or "inbox").strip()
        lower = key.lower()
        if lower in DEFAULT_FOLDERS:
            return namespace.GetDefaultFolder(DEFAULT_FOLDERS[lower])

        parts = [p.strip() for p in re.split(r"[/\\]+", key) if p.strip()]
        if not parts:
            return namespace.GetDefaultFolder(DEFAULT_FOLDERS["inbox"])

        # Try matching a top-level store first, otherwise start from default Inbox's parent store
        root = None
        for store in namespace.Folders:
            if _safe_str(getattr(store, "Name", "")).lower() == parts[0].lower():
                root = store
                parts = parts[1:]
                break

        if root is None:
            inbox = namespace.GetDefaultFolder(DEFAULT_FOLDERS["inbox"])
            root = inbox.Parent

        current = root
        for part in parts:
            matched = None
            for sub in current.Folders:
                if _safe_str(getattr(sub, "Name", "")).lower() == part.lower():
                    matched = sub
                    break
            if matched is None:
                raise ValueError(f"Outlook folder not found: {folder!r} (missing {part!r})")
            current = matched
        return current

    def list_folders(self, max_depth: int = 3) -> list[dict[str, Any]]:
        """List available Outlook mail folders up to max_depth."""
        _, namespace = self._connect()
        results: list[dict[str, Any]] = []

        def _walk(folder_obj: Any, prefix: str, depth: int) -> None:
            name = _safe_str(getattr(folder_obj, "Name", ""))
            path = f"{prefix}/{name}" if prefix else name
            if depth > 0:
                items = getattr(folder_obj, "Items", None)
                results.append(
                    {
                        "name": name,
                        "path": path,
                        "total_items": int(getattr(items, "Count", 0) or 0),
                        "unread_items": int(getattr(folder_obj, "UnReadItemCount", 0) or 0),
                    }
                )
            if depth < max_depth:
                for sub in getattr(folder_obj, "Folders", []):
                    _walk(sub, path, depth + 1)

        for store in namespace.Folders:
            _walk(store, "", 0)
        return results

    def get_recent_emails(
        self,
        folder: str = "inbox",
        limit: int = 20,
        unread_only: bool = False,
    ) -> list[dict[str, Any]]:
        """Fetch recent emails from a folder, newest first."""
        clamped_limit = max(1, min(limit, 100))
        _, namespace = self._connect()
        target_folder = self._resolve_folder(namespace, folder)
        items = target_folder.Items
        items.Sort("[ReceivedTime]", True)

        results: list[dict[str, Any]] = []
        for item in items:
            if getattr(item, "Class", None) != OL_CLASS_MAIL:
                continue
            if unread_only and not bool(getattr(item, "UnRead", False)):
                continue
            results.append(_mail_summary(item))
            if len(results) >= clamped_limit:
                break
        return results

    def search_emails(
        self,
        query: str = "",
        sender: str = "",
        subject: str = "",
        days_back: int = 30,
        folder: str = "inbox",
        limit: int = 25,
    ) -> list[dict[str, Any]]:
        """Search emails by text, sender, subject, and recency."""
        clamped_limit = max(1, min(limit, 100))
        _, namespace = self._connect()
        target_folder = self._resolve_folder(namespace, folder)
        items = target_folder.Items

        cutoff: datetime | None = None
        if days_back > 0:
            cutoff = datetime.now() - timedelta(days=days_back)
            restrict_str = cutoff.strftime("%m/%d/%Y %I:%M %p")
            try:
                items = items.Restrict(f"[ReceivedTime] >= '{restrict_str}'")
            except Exception:
                # Fallback to in-Python date filtering if locale format differs
                pass

        items.Sort("[ReceivedTime]", True)

        q_low = query.strip().lower()
        sender_low = sender.strip().lower()
        subject_low = subject.strip().lower()

        results: list[dict[str, Any]] = []
        for item in items:
            if getattr(item, "Class", None) != OL_CLASS_MAIL:
                continue

            if cutoff is not None:
                recv_dt = _to_naive_datetime(getattr(item, "ReceivedTime", None))
                if recv_dt is not None and recv_dt < cutoff:
                    continue

            subj = _safe_str(getattr(item, "Subject", ""))
            s_name = _safe_str(getattr(item, "SenderName", ""))
            s_email = _safe_str(getattr(item, "SenderEmailAddress", ""))
            body = _safe_str(getattr(item, "Body", ""))

            if sender_low and sender_low not in s_name.lower() and sender_low not in s_email.lower():
                continue
            if subject_low and subject_low not in subj.lower():
                continue
            if q_low and (
                q_low not in subj.lower()
                and q_low not in body.lower()
                and q_low not in s_name.lower()
                and q_low not in s_email.lower()
            ):
                continue

            results.append(_mail_summary(item))
            if len(results) >= clamped_limit:
                break
        return results

    def get_email_body(
        self,
        entry_id: str,
        include_html: bool = False,
    ) -> dict[str, Any]:
        """Retrieve full email headers, body, and attachment metadata."""
        if not entry_id.strip():
            raise ValueError("entry_id must not be empty.")
        _, namespace = self._connect()
        item = namespace.GetItemFromID(entry_id)

        attachments_list: list[dict[str, Any]] = []
        attachments = getattr(item, "Attachments", None)
        if attachments is not None:
            count = int(getattr(attachments, "Count", 0) or 0)
            for idx in range(1, count + 1):
                att = attachments.Item(idx)
                attachments_list.append(
                    {
                        "index": idx,
                        "filename": _safe_str(getattr(att, "FileName", f"attachment_{idx}")),
                        "size": int(getattr(att, "Size", 0) or 0),
                    }
                )

        data: dict[str, Any] = {
            "entry_id": _safe_str(getattr(item, "EntryID", entry_id)),
            "subject": _safe_str(getattr(item, "Subject", "")),
            "sender_name": _safe_str(getattr(item, "SenderName", "")),
            "sender_email": _safe_str(getattr(item, "SenderEmailAddress", "")),
            "to": _safe_str(getattr(item, "To", "")),
            "cc": _safe_str(getattr(item, "CC", "")),
            "received_time": _format_received_time(getattr(item, "ReceivedTime", None)),
            "unread": bool(getattr(item, "UnRead", False)),
            "conversation_topic": _safe_str(getattr(item, "ConversationTopic", "")),
            "body": _safe_str(getattr(item, "Body", "")),
            "attachments": attachments_list,
        }
        if include_html:
            data["html_body"] = _safe_str(getattr(item, "HTMLBody", ""))
        return data

    def save_attachments(self, entry_id: str, dest_dir: str) -> list[dict[str, Any]]:
        """Save all attachments from an email to dest_dir safely."""
        if not entry_id.strip():
            raise ValueError("entry_id must not be empty.")
        target_dir = Path(dest_dir).expanduser().resolve()
        target_dir.mkdir(parents=True, exist_ok=True)

        _, namespace = self._connect()
        item = namespace.GetItemFromID(entry_id)
        attachments = getattr(item, "Attachments", None)
        if attachments is None or int(getattr(attachments, "Count", 0) or 0) == 0:
            return []

        saved: list[dict[str, Any]] = []
        count = int(attachments.Count)
        for idx in range(1, count + 1):
            att = attachments.Item(idx)
            safe_name = _sanitize_filename(_safe_str(getattr(att, "FileName", f"attachment_{idx}")))
            dest_path = _unique_path(target_dir, safe_name)
            att.SaveAsFile(str(dest_path))
            saved.append(
                {
                    "filename": dest_path.name,
                    "path": str(dest_path),
                    "size": int(getattr(att, "Size", 0) or 0),
                }
            )
        return saved

    def mark_as_read(self, entry_id: str, read: bool = True) -> dict[str, Any]:
        """Mark an email as read or unread."""
        if not entry_id.strip():
            raise ValueError("entry_id must not be empty.")
        _, namespace = self._connect()
        item = namespace.GetItemFromID(entry_id)
        item.UnRead = not read
        item.Save()
        return {
            "entry_id": _safe_str(getattr(item, "EntryID", entry_id)),
            "unread": bool(item.UnRead),
        }

    def _populate_mail_item(
        self,
        mail: Any,
        to: str,
        subject: str,
        body: str,
        cc: str = "",
        bcc: str = "",
        html: bool = False,
        attachments: list[str] | None = None,
    ) -> None:
        mail.To = to
        if cc:
            mail.CC = cc
        if bcc:
            mail.BCC = bcc
        mail.Subject = subject
        if html:
            mail.HTMLBody = body
        else:
            mail.Body = body

        for file_path in attachments or []:
            resolved = Path(file_path).expanduser().resolve()
            if not resolved.is_file():
                raise FileNotFoundError(f"Attachment not found: {file_path}")
            mail.Attachments.Add(str(resolved))

    def create_draft(
        self,
        to: str,
        subject: str,
        body: str,
        cc: str = "",
        bcc: str = "",
        html: bool = False,
        attachments: list[str] | None = None,
    ) -> dict[str, Any]:
        """Create and save an email draft in Outlook Drafts without sending."""
        app, _ = self._connect()
        mail = app.CreateItem(OL_MAIL_ITEM)
        self._populate_mail_item(mail, to, subject, body, cc=cc, bcc=bcc, html=html, attachments=attachments)
        mail.Save()
        return {
            "status": "draft_saved",
            "entry_id": _safe_str(getattr(mail, "EntryID", "")),
            "subject": _safe_str(getattr(mail, "Subject", subject)),
            "to": _safe_str(getattr(mail, "To", to)),
        }

    def reply_draft(
        self,
        entry_id: str,
        body: str,
        reply_all: bool = False,
    ) -> dict[str, Any]:
        """Create a reply or reply-all draft for an existing email."""
        if not entry_id.strip():
            raise ValueError("entry_id must not be empty.")
        _, namespace = self._connect()
        item = namespace.GetItemFromID(entry_id)
        reply = item.ReplyAll() if reply_all else item.Reply()
        existing = _safe_str(getattr(reply, "Body", ""))
        reply.Body = f"{body}\n\n{existing}" if existing else body
        reply.Save()
        return {
            "status": "reply_draft_saved",
            "entry_id": _safe_str(getattr(reply, "EntryID", "")),
            "subject": _safe_str(getattr(reply, "Subject", "")),
            "to": _safe_str(getattr(reply, "To", "")),
        }

    def send_email(
        self,
        to: str,
        subject: str,
        body: str,
        cc: str = "",
        bcc: str = "",
        html: bool = False,
        attachments: list[str] | None = None,
        confirm_send: bool = False,
    ) -> dict[str, Any]:
        """Send an email directly via Classic Outlook (requires confirm_send=True)."""
        if not confirm_send:
            raise ValueError(
                "Refusing to send email without confirm_send=True. "
                "Use create_draft to stage a draft, or pass confirm_send=True after user confirmation."
            )
        if not to.strip():
            raise ValueError("Recipient 'to' must not be empty.")

        app, _ = self._connect()
        mail = app.CreateItem(OL_MAIL_ITEM)
        self._populate_mail_item(mail, to, subject, body, cc=cc, bcc=bcc, html=html, attachments=attachments)
        mail.Send()
        return {
            "status": "sent",
            "subject": subject,
            "to": to,
        }
