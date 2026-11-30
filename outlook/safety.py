"""Startup self-check: the agent refuses to run if its own code can change your mailbox.

It scans every .py file in this folder for Outlook calls that send, reply, forward,
delete, move, copy, or modify mail, or that touch rules or the Outbox. The only
calls allowed are the two marked "SAFETY-ALLOW" in outlook_client.send_to_self
(send or save-to-Drafts of the digest, which is verified to be addressed only to you).

Run it on its own any time:  python safety.py
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
MARKER = "SAFETY-" + "ALLOW"  # split so this file doesn't whitelist itself

# Outlook object-model members that send, change, or remove mail.
FORBIDDEN = [
    "Send", "SendAndReceive", "Reply", "ReplyAll", "Forward", "Respond",
    "Delete", "PermanentDelete", "Remove", "Move", "MoveTo", "CopyTo", "Copy",
    "Save", "SaveAs", "Close", "ClearConversation", "SetAlwaysDelete", "SetAlwaysMoveToFolder",
    "Execute", "Rules", "GetRules", "AddStoreEx", "RemoveStore",
    "UnRead", "FlagStatus", "FlagRequest", "MarkAsTask", "ClearTaskFlag", "Categories",
    "Recipients.Add", "To", "CC", "BCC",
]
_CALL = re.compile(r"\.(" + "|".join(re.escape(n) for n in FORBIDDEN) + r")\b(?!_)")
# Plain assignments like mail.To = ... ; attribute reads like (mail.CC or "") are fine.
_ASSIGN = re.compile(r"\.(To|CC|BCC|UnRead|FlagStatus|Categories|Subject|Body|HTMLBody)\s*=(?!=)")

# Lines allowed to touch these names without a marker: reading recipients for checks,
# and building the brand-new digest message inside send_to_self.
_READ_ONLY_OK = re.compile(
    r'getattr\(item, "(To|CC)"|mail\.(CC|BCC) or|recips\.Count|'
    r"mail\.Recipients\.Add\(self\.my_address\)|mail\.(Subject|HTMLBody) = "
)


def problems() -> list[str]:
    found = []
    for path in sorted(HERE.glob("*.py")):
        if path.name == Path(__file__).name:
            continue
        for n, line in enumerate(path.read_text(encoding="utf-8").splitlines(), 1):
            code = line.split("#", 1)[0]
            if MARKER in line or not code.strip():
                continue
            if _READ_ONLY_OK.search(code):
                continue
            if _CALL.search(code) or _ASSIGN.search(code):
                found.append(f"{path.name}:{n}: {line.strip()}")
    return found


def verify_code_safety() -> None:
    bad = problems()
    if bad:
        raise SystemExit(
            "SAFETY CHECK FAILED - the code contains calls that could send, delete or change mail:\n  "
            + "\n  ".join(bad)
        )


if __name__ == "__main__":
    bad = problems()
    if bad:
        print("FAILED:\n  " + "\n  ".join(bad))
        sys.exit(1)
    print("OK: no code path sends, deletes, moves or modifies mail (other than the digest to you).")
