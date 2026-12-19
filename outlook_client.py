"""Thin wrapper around the Outlook COM API (Windows only)."""

from __future__ import annotations

# Values of Outlook's OlDefaultFolders enumeration.
FOLDER_IDS = {
    "deleted": 3,
    "outbox": 4,
    "sent": 5,
    "inbox": 6,
    "drafts": 16,
    "junk": 23,
}

MAIL_ITEM_CLASS = 43  # olMail
PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"


def connect():
    """Return the Outlook MAPI namespace."""
    try:
        import win32com.client  # imported lazily so tests run anywhere
    except ImportError as exc:  # pragma: no cover
        raise RuntimeError(
            "pywin32 is required and only available on Windows. "
            "Run: pip install pywin32"
        ) from exc
    return win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")


def get_folder(namespace, name: str):
    key = name.lower()
    if key not in FOLDER_IDS:
        raise ValueError(
            f"Unknown folder '{name}'. Choose from: {', '.join(sorted(FOLDER_IDS))}"
        )
    return namespace.GetDefaultFolder(FOLDER_IDS[key])


def resolve_smtp_address(mail) -> str:
    """Return a real SMTP address.

    For internal Exchange senders, ``SenderEmailAddress`` is an X500 path
    (``/O=EXCHANGELABS/...``), which is useless in a spreadsheet.
    """
    address = getattr(mail, "SenderEmailAddress", "") or ""
    if getattr(mail, "SenderEmailType", "") != "EX":
        return address
    try:
        user = mail.Sender.GetExchangeUser()
        if user is not None and user.PrimarySmtpAddress:
            return user.PrimarySmtpAddress
    except Exception:
        pass
    try:
        return mail.Sender.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS)
    except Exception:
        return address
