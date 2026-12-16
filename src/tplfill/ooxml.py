"""Shared helpers for reading OOXML ZIP packages."""

from __future__ import annotations

import codecs
import re
import zipfile
import zlib

# Failures ``zipfile`` can raise while reading a damaged or unsupported
# archive. ``NotImplementedError`` is a ``RuntimeError`` subclass and
# covers unknown compression methods.
ZIP_READ_ERRORS = (
    zipfile.BadZipFile,
    RuntimeError,
    EOFError,
    zlib.error,
)

_DECLARATION = re.compile(
    rb'<\?xml[^>]*encoding\s*=\s*["\']([^"\']+)["\']', re.IGNORECASE
)


def decode_xml(raw: bytes) -> str:
    """Decode XML bytes, honouring a byte-order mark or declared encoding.

    OOXML parts are normally UTF-8, but UTF-16 is legal. The declared
    encoding is used when there is no BOM; if it is unknown or the bytes
    do not decode, ``ValueError`` is raised.

    Args:
        raw: Raw bytes of one XML part.

    Returns:
        The decoded XML text.
    """
    if raw.startswith(codecs.BOM_UTF8):
        return raw.decode("utf-8-sig")
    if raw.startswith((codecs.BOM_UTF16_LE, codecs.BOM_UTF16_BE)):
        return raw.decode("utf-16")

    declared = _DECLARATION.search(raw)
    encoding = "utf-8"
    if declared is not None:
        encoding = declared.group(1).decode("ascii", errors="replace")
    try:
        return raw.decode(encoding)
    except (LookupError, UnicodeDecodeError) as exc:
        raise ValueError(f"cannot decode XML as {encoding}: {exc}") from exc
