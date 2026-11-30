"""Unit tests for OutlookClient and ComWorker using mocked COM objects."""

from __future__ import annotations

from datetime import datetime, timedelta
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock

import pytest

from outlook_mcp.com_worker import ComWorker
from outlook_mcp.outlook_client import OL_CLASS_MAIL, OutlookClient


class _FakeCollection:
    """Minimal COM-like collection supporting iteration, Sort, Restrict, Count, Item(1-based)."""

    def __init__(self, items: list[object]) -> None:
        self._items = list(items)
        self.Count = len(self._items)

    def __iter__(self):
        return iter(self._items)

    def Item(self, idx: int) -> object:
        return self._items[idx - 1]

    def Sort(self, _prop: str, _descending: bool = False) -> None:
        self._items.sort(key=lambda x: getattr(x, "ReceivedTime", datetime.min), reverse=_descending)

    def Restrict(self, _filter: str) -> "_FakeCollection":
        return self


def _make_mail(
    entry_id: str,
    subject: str,
    sender_name: str = "Alice",
    sender_email: str = "alice@example.com",
    body: str = "Hello world",
    received_time: datetime | None = None,
    unread: bool = True,
    attachments: list[tuple[str, int, bytes]] | None = None,
    item_class: int = OL_CLASS_MAIL,
) -> MagicMock:
    mail = MagicMock()
    mail.Class = item_class
    mail.EntryID = entry_id
    mail.Subject = subject
    mail.SenderName = sender_name
    mail.SenderEmailAddress = sender_email
    mail.To = "me@example.com"
    mail.CC = ""
    mail.Body = body
    mail.HTMLBody = f"<p>{body}</p>"
    mail.ReceivedTime = received_time or datetime.now()
    mail.UnRead = unread
    mail.ConversationTopic = subject

    att_objs = []
    for fname, size, content in attachments or []:
        att = MagicMock()
        att.FileName = fname
        att.Size = size

        def _save_as(path_str: str, data: bytes = content) -> None:
            Path(path_str).write_bytes(data)

        att.SaveAsFile.side_effect = _save_as
        att_objs.append(att)

    mail.Attachments = _FakeCollection(att_objs)
    return mail


def _make_client_with_mails(mails: list[object]) -> tuple[OutlookClient, MagicMock, MagicMock]:
    inbox = MagicMock()
    inbox.Name = "Inbox"
    inbox.Items = _FakeCollection(mails)
    inbox.UnReadItemCount = sum(1 for m in mails if getattr(m, "UnRead", False))

    sub = MagicMock()
    sub.Name = "Projects"
    sub.Items = _FakeCollection([])
    sub.UnReadItemCount = 0
    sub.Folders = _FakeCollection([])
    inbox.Folders = _FakeCollection([sub])

    root_store = MagicMock()
    root_store.Name = "user@example.com"
    root_store.Folders = _FakeCollection([inbox])
    inbox.Parent = root_store

    namespace = MagicMock()
    namespace.Folders = _FakeCollection([root_store])
    namespace.GetDefaultFolder.side_effect = lambda idx: inbox if idx == 6 else MagicMock(Items=_FakeCollection([]))

    by_id = {getattr(m, "EntryID", ""): m for m in mails if hasattr(m, "EntryID")}
    namespace.GetItemFromID.side_effect = lambda eid: by_id[eid]

    app = MagicMock()
    app.GetNamespace.return_value = namespace

    client = OutlookClient(outlook_factory=lambda: app)
    return client, app, namespace


def test_list_folders() -> None:
    client, _, _ = _make_client_with_mails([])
    folders = client.list_folders(max_depth=3)
    paths = [f["path"] for f in folders]
    assert "user@example.com/Inbox" in paths
    assert "user@example.com/Inbox/Projects" in paths


def test_get_recent_emails_filters_unread_and_non_mail() -> None:
    now = datetime.now()
    m1 = _make_mail("id-1", "First", received_time=now - timedelta(hours=2), unread=False)
    m2 = _make_mail("id-2", "Second", received_time=now - timedelta(hours=1), unread=True)
    meeting = _make_mail("id-3", "Meeting", received_time=now, unread=True, item_class=53)

    client, _, _ = _make_client_with_mails([m1, m2, meeting])
    recent = client.get_recent_emails(unread_only=True, limit=10)
    assert [m["entry_id"] for m in recent] == ["id-2"]


def test_search_emails_by_query_sender_and_days() -> None:
    now = datetime.now()
    old = _make_mail("old", "Invoice 100", sender_name="Bob", received_time=now - timedelta(days=45))
    match = _make_mail("match", "Invoice 202", sender_name="Bob", body="Please pay", received_time=now - timedelta(days=2))
    other = _make_mail("other", "Lunch", sender_name="Carol", received_time=now - timedelta(days=1))

    client, _, _ = _make_client_with_mails([old, match, other])
    results = client.search_emails(query="pay", sender="bob", days_back=30)
    assert [r["entry_id"] for r in results] == ["match"]


def test_get_email_body_and_save_attachments_sanitizes_traversal(tmp_path: Path) -> None:
    mail = _make_mail(
        "id-att",
        "Report",
        attachments=[
            ("../../evil.txt", 4, b"safe"),
            ("../../evil.txt", 4, b"dup"),
        ],
    )
    client, _, _ = _make_client_with_mails([mail])

    body = client.get_email_body("id-att", include_html=True)
    assert body["subject"] == "Report"
    assert len(body["attachments"]) == 2
    assert "html_body" in body

    saved = client.save_attachments("id-att", str(tmp_path))
    assert len(saved) == 2
    saved_paths = [Path(s["path"]) for s in saved]
    assert all(p.parent == tmp_path.resolve() for p in saved_paths)
    assert [p.name for p in saved_paths] == ["evil.txt", "evil (1).txt"]
    assert saved_paths[0].read_bytes() == b"safe"
    assert saved_paths[1].read_bytes() == b"dup"


def test_create_draft_and_reply_draft() -> None:
    orig = _make_mail("orig-1", "Question", body="Original text")
    reply_obj = MagicMock()
    reply_obj.EntryID = "reply-1"
    reply_obj.Subject = "RE: Question"
    reply_obj.To = "alice@example.com"
    reply_obj.Body = "-----Original-----\nOriginal text"
    orig.Reply.return_value = reply_obj

    client, app, _ = _make_client_with_mails([orig])
    draft_mail = MagicMock()
    draft_mail.EntryID = "draft-1"
    draft_mail.Subject = "Hello"
    draft_mail.To = "bob@example.com"
    app.CreateItem.return_value = draft_mail

    res = client.create_draft(to="bob@example.com", subject="Hello", body="Hi Bob")
    assert res["status"] == "draft_saved"
    draft_mail.Save.assert_called_once()
    draft_mail.Send.assert_not_called()

    rep = client.reply_draft("orig-1", "Thanks!")
    assert rep["status"] == "reply_draft_saved"
    assert reply_obj.Body.startswith("Thanks!")
    reply_obj.Save.assert_called_once()


def test_send_email_requires_confirm_send() -> None:
    client, app, _ = _make_client_with_mails([])
    with pytest.raises(ValueError, match="confirm_send=True"):
        client.send_email(to="bob@example.com", subject="Test", body="Hi")

    sent_mail = MagicMock()
    app.CreateItem.return_value = sent_mail
    res = client.send_email(
        to="bob@example.com",
        subject="Test",
        body="Hi",
        confirm_send=True,
    )
    assert res["status"] == "sent"
    sent_mail.Send.assert_called_once()


def test_mark_as_read() -> None:
    mail = _make_mail("id-read", "Unread mail", unread=True)
    client, _, _ = _make_client_with_mails([mail])
    res = client.mark_as_read("id-read", read=True)
    assert res["unread"] is False
    mail.Save.assert_called_once()


def test_com_worker_executes_callable() -> None:
    worker = ComWorker()
    try:
        out = worker.run(lambda x, y=1: x + y, 2, y=3)
        assert out == 5
    finally:
        worker.close()
