"""Outlook access through the desktop client's COM interface (Windows only).

Uses the Outlook profile you are already signed into, so no extra credentials
or server access are needed. It only reads mail from the folders you configure.
The one thing it ever writes is the digest, and that can only be addressed to
your own mailbox (there is no recipient parameter on purpose).
"""
from __future__ import annotations

import datetime as dt
import logging
import re
import time

import pythoncom
import win32com.client

log = logging.getLogger(__name__)

OL_FOLDER_SENT = 5
OL_FOLDER_INBOX = 6
OL_MAIL = 43
OL_MEETING_CLASSES = {53, 54, 55, 56, 57}  # request, cancel, accept, decline, tentative

_SUBJ_PREFIX = re.compile(r"^\s*((re|fw|fwd|aw|wg)\s*:\s*)+", re.I)


def normalize_subject(s: str) -> str:
    return _SUBJ_PREFIX.sub("", s or "").strip().lower()


def _local(t) -> dt.datetime:
    # pywin32 returns local wall-clock time labelled as UTC; keep the wall clock.
    return dt.datetime(t.year, t.month, t.day, t.hour, t.minute, t.second)


def _split_names(field: str) -> list[str]:
    return [n.strip().strip("'\"").lower() for n in (field or "").split(";") if n.strip()]


class Outlook:
    def __init__(self) -> None:
        pythoncom.CoInitialize()
        self.app = win32com.client.Dispatch("Outlook.Application")
        self.ns = self.app.GetNamespace("MAPI")
        self.inbox = self.ns.GetDefaultFolder(OL_FOLDER_INBOX)
        self.sent = self.ns.GetDefaultFolder(OL_FOLDER_SENT)
        self.root = self.inbox.Parent  # top of your mailbox
        me = self.ns.CurrentUser
        self.my_name = me.Name or ""
        self.my_address = (self._smtp(me.AddressEntry) or "").lower()

    # ---------- helpers ----------
    @staticmethod
    def _smtp(entry) -> str:
        """Best-effort SMTP address for an Exchange or internet address entry."""
        if entry is None:
            return ""
        try:
            if entry.Type == "EX":
                exu = entry.GetExchangeUser()
                if exu is not None:
                    return exu.PrimarySmtpAddress or ""
            return entry.Address or ""
        except Exception:
            return ""

    def resolve_folder(self, path: str):
        """'Inbox', 'Inbox/Leadership', 'Sent Items' ... relative to the mailbox root."""
        if path.strip().lower() in ("sent items", "@sent"):
            return self.sent
        folder = self.root
        for part in [p for p in path.replace("\\", "/").split("/") if p]:
            try:
                folder = folder.Folders.Item(part)
            except Exception:
                names = [f.Name for f in folder.Folders]
                raise KeyError(
                    f"Folder '{part}' not found under '{folder.Name}'. Available: {names}"
                ) from None
        return folder

    def list_folders(self, folder=None, prefix: str = "") -> list[tuple[str, int]]:
        folder = folder or self.root
        out: list[tuple[str, int]] = []
        for f in folder.Folders:
            path = f"{prefix}{f.Name}"
            try:
                count = f.Items.Count
            except Exception:
                count = -1
            out.append((path, count))
            out.extend(self.list_folders(f, path + "/"))
        return out

    # ---------- reading ----------
    def iter_messages(self, folder, since: dt.datetime, sent_folder: bool = False):
        """Yield message records newer than `since`, newest first."""
        field = "SentOn" if sent_folder else "ReceivedTime"
        items = folder.Items
        items.Sort(f"[{field}]", True)
        item = items.GetFirst()
        while item is not None:
            try:
                cls = item.Class
                if cls == OL_MAIL or cls in OL_MEETING_CLASSES:
                    when = _local(getattr(item, field))
                    if when < since:
                        break
                    yield self._record(item, when, cls, sent_folder)
            except Exception as e:  # one odd item shouldn't stop the run
                log.warning("Skipping an item in %s: %s", folder.Name, e)
            item = items.GetNext()

    def _record(self, item, when: dt.datetime, cls: int, sent_folder: bool) -> dict:
        try:
            if item.SenderEmailType == "EX":
                sender_addr = self._smtp(item.Sender)
            else:
                sender_addr = item.SenderEmailAddress or ""
        except Exception:
            sender_addr = ""
        sender_addr = sender_addr.lower()

        to_field = getattr(item, "To", "") or ""
        cc_field = getattr(item, "CC", "") or ""
        me = self.my_name.lower()
        addr = self.my_address
        to_me = me in _split_names(to_field) or bool(addr and addr in to_field.lower())
        cc_me = me in _split_names(cc_field) or bool(addr and addr in cc_field.lower())

        subject = getattr(item, "Subject", "") or ""
        conv = getattr(item, "ConversationID", "") or ""
        if not conv:
            conv = "subj:" + normalize_subject(subject)

        return {
            "entry_id": item.EntryID,
            "conversation_id": conv,
            "topic": getattr(item, "ConversationTopic", "") or subject,
            "received": when.strftime("%Y-%m-%d %H:%M:%S"),
            "sender_name": getattr(item, "SenderName", "") or "",
            "sender_addr": sender_addr,
            "to_me": int(to_me),
            "cc_me": int(cc_me),
            "from_me": int(sent_folder or (bool(addr) and sender_addr == addr)),
            "importance": int(getattr(item, "Importance", 1) or 1),
            "is_meeting": int(cls in OL_MEETING_CLASSES),
            "subject": subject,
            "body": (getattr(item, "Body", "") or "")[:20000],
        }

    # ---------- the only write: the digest, to yourself ----------
    def _assert_only_me(self, mail) -> None:
        """Refuse to continue unless the message has exactly one recipient: you."""
        if (mail.CC or "").strip() or (mail.BCC or "").strip():
            raise PermissionError("Digest has CC/BCC recipients; refusing to send.")
        recips = mail.Recipients
        if recips.Count != 1:
            raise PermissionError(f"Digest has {recips.Count} recipients; refusing to send.")
        r = recips.Item(1)
        addr = (self._smtp(r.AddressEntry) or r.Address or "").lower()
        if r.Type != 1 or addr != self.my_address:
            raise PermissionError(f"Digest recipient '{addr}' is not you; refusing to send.")

    def send_to_self(self, subject: str, html: str, delivery: str = "send",
                     expected_address: str = "") -> None:
        if not self.my_address:
            raise RuntimeError("Couldn't work out your own email address from Outlook.")
        if expected_address and expected_address.strip().lower() != self.my_address:
            raise PermissionError(
                f"Outlook is signed in as {self.my_address}, not {expected_address}; refusing to send."
            )
        mail = self.app.CreateItem(0)  # new olMailItem; nothing existing is touched
        mail.Subject = subject
        mail.HTMLBody = html
        r = mail.Recipients.Add(self.my_address)
        r.Type = 1  # olTo
        if not r.Resolve():
            raise RuntimeError(f"Outlook couldn't resolve {self.my_address}")
        self._assert_only_me(mail)
        if delivery == "draft":
            mail.Save()  # SAFETY-ALLOW: saves the new digest to your Drafts
            return
        self._assert_only_me(mail)  # re-check immediately before sending
        mail.Send()  # SAFETY-ALLOW: the digest, verified above to be addressed only to you
        time.sleep(10)  # let Outlook pick it up from the Outbox before the process exits
