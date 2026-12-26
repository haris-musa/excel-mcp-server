"""Which external addresses a hyperlink may have, for links the server writes and for uploads."""

from urllib.parse import urlsplit

SCHEMES = frozenset({"http", "https", "mailto"})
# Credentials and network shares, and characters that stop Excel from opening the workbook.
_REFUSED_IN_HOST = frozenset('@\\ %"<>^`{}')


def is_allowed_address(target: str) -> bool:
    """A full http, https or mailto address; web addresses may not carry credentials.

    Everything else opens something outside the browser or the mail client when clicked:
    file paths, network shares, ``smb:``, ``ms-excel:``, ``search-ms:``, ``javascript:``.
    """
    if any(ord(char) < 32 for char in target):
        return False
    try:
        parts = urlsplit(target)
        _ = parts.port  # reading it is what checks it
    except ValueError:
        return False
    if parts.scheme not in SCHEMES:
        return False
    if parts.scheme == "mailto":
        return bool(parts.path)
    return bool(parts.hostname) and _REFUSED_IN_HOST.isdisjoint(parts.netloc)
