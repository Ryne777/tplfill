"""Tests for tplfill.ooxml.decode_xml."""

from __future__ import annotations

import codecs

import pytest

from tplfill.ooxml import decode_xml


def test_decodes_plain_utf8():
    text = '<?xml version="1.0" encoding="UTF-8"?><root>Привет</root>'
    assert decode_xml(text.encode("utf-8")) == text


def test_strips_utf8_bom():
    text = '<?xml version="1.0" encoding="UTF-8"?><root>Привет</root>'
    raw = codecs.BOM_UTF8 + text.encode("utf-8")
    assert decode_xml(raw) == text


def test_decodes_utf16_bom():
    text = '<?xml version="1.0" encoding="UTF-16"?><root>Привет</root>'
    assert decode_xml(text.encode("utf-16")) == text


def test_decodes_declared_encoding_with_spaces():
    text = '<?xml version="1.0" encoding = "windows-1251"?><root>Привет</root>'
    assert decode_xml(text.encode("windows-1251")) == text


def test_unknown_encoding_raises_value_error():
    raw = '<?xml version="1.0" encoding="x-unknown"?><root/>'.encode("ascii")
    with pytest.raises(ValueError):
        decode_xml(raw)


def test_invalid_bytes_raise_value_error():
    with pytest.raises(ValueError):
        decode_xml(b"\x80")
