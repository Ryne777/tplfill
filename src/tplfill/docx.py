"""Find and replace {{placeholder}} fields in .docx files.

A .docx file is a ZIP archive; document text lives in the word/*.xml
parts (document, headers, footers, footnotes, endnotes). Word often
splits a single visible text piece across several ``<w:t>`` runs (for
example when formatting changes in the middle of the field), so
placeholders are matched on the joined text of every paragraph and the
replacement is written back into the run that owns the match.

Only the standard library is used.
"""

from __future__ import annotations

import copy
import io
import re
import xml.etree.ElementTree as ET
import zipfile

from .ooxml import ZIP_READ_ERRORS, decode_xml
from .placeholders import PLACEHOLDER_RE as _PLACEHOLDER

_WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
_DOCUMENT_XML = "word/document.xml"
_NS_DECL = re.compile(r'xmlns(?::([A-Za-z][\w.-]*))?="([^"]+)"')
_RESERVED_PREFIX = re.compile(r"ns\d+$")
_START_TAG = re.compile(r"<[^>]+>")


class DocxError(ValueError):
    """Raised when a .docx file cannot be read or written back."""


def extract_placeholders(data: bytes) -> set[str]:
    """Return the set of placeholder names found in a .docx document.

    Args:
        data: Raw bytes of a .docx file.

    Returns:
        Placeholder names (inner text of ``{{...}}``), trimmed of
        surrounding whitespace.

    Raises:
        DocxError: If the data is not a readable .docx file.
    """
    found: set[str] = set()
    for _, root, _ in _text_parts(data):
        for paragraph in root.iter(f"{{{_WORD_NS}}}p"):
            for match in _PLACEHOLDER.finditer(_paragraph_text(paragraph)):
                found.add(match.group(1))
    return found


def fill(data: bytes, values: dict[str, str]) -> bytes:
    """Return new .docx bytes with every known placeholder replaced.

    Only fields present in ``values`` are replaced; unknown fields stay
    untouched. Parts without replacements are kept byte-for-byte, and
    if nothing is replaced anywhere the original bytes are returned
    unchanged.

    Args:
        data: Raw bytes of a .docx file.
        values: Mapping of placeholder name to its value.

    Raises:
        DocxError: If the data is not a readable .docx file.
    """
    replacements: dict[str, bytes] = {}
    for part, root, declared in _text_parts(data):
        touched = False
        for paragraph in root.iter(f"{{{_WORD_NS}}}p"):
            if _fill_paragraph(paragraph, values):
                touched = True
        if touched:
            replacements[part] = _serialize_document(root, declared)
    if not replacements:
        return data
    try:
        return _rewrite_zip(data, replacements)
    except ZIP_READ_ERRORS as exc:
        raise DocxError("not a valid .docx: corrupt or unreadable ZIP archive") from exc


def text_blocks(data: bytes) -> list[tuple[str, str]]:
    """Return ``(part name, paragraph text)`` for every non-empty paragraph.

    Used by the read-only preview; the document is never modified.
    """
    blocks: list[tuple[str, str]] = []
    for part, root, _ in _text_parts(data):
        for paragraph in root.iter(f"{{{_WORD_NS}}}p"):
            text = _paragraph_text(paragraph)
            if text.strip():
                blocks.append((part, text))
    return blocks


def _text_parts(data: bytes) -> list[tuple[str, ET.Element, dict[str, str]]]:
    """Yield (part name, parsed root, namespace declarations) for word/*.xml."""
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            names = archive.namelist()
            if _DOCUMENT_XML not in names:
                raise DocxError("not a .docx file: word/document.xml is missing")
            parts = []
            for name in [n for n in names if n.startswith("word/") and n.endswith(".xml")]:
                raw = archive.read(name)
                text = _decode_xml(name, raw)
                declared = _declared_prefixes(text)
                parts.append((name, _parse_xml_part(name, text), declared))
    except ZIP_READ_ERRORS as exc:
        raise DocxError("not a valid .docx: corrupt or unreadable ZIP archive") from exc
    return parts


def _decode_xml(name: str, raw: bytes) -> str:
    """Decode one XML part, converting decoding problems to DocxError."""
    try:
        return decode_xml(raw)
    except ValueError as exc:
        raise DocxError(f"cannot decode {name} inside the .docx: {exc}") from exc


def _parse_xml_part(name: str, text: str) -> ET.Element:
    for prefix, uri in _declared_prefixes(text).items():
        if prefix and not _RESERVED_PREFIX.match(prefix):
            ET.register_namespace(prefix, uri)
    try:
        return ET.fromstring(text)
    except ET.ParseError as exc:
        raise DocxError(f"corrupt {name} inside the .docx: {exc}") from exc


def _declared_prefixes(text: str) -> dict[str, str]:
    """Map namespace prefix to URI as declared in the XML (last one wins)."""
    result: dict[str, str] = {}
    for match in _NS_DECL.finditer(text):
        result[match.group(1) or ""] = match.group(2)
    return result


def _paragraph_text(paragraph: ET.Element) -> str:
    return "".join(node.text or "" for node in paragraph.iter(f"{{{_WORD_NS}}}t"))


def _fill_paragraph(paragraph: ET.Element, values: dict[str, str]) -> bool:
    """Replace known placeholders inside one paragraph. True on change."""
    nodes = list(paragraph.iter(f"{{{_WORD_NS}}}t"))
    texts = [node.text or "" for node in nodes]
    full = "".join(texts)
    if "{{" not in full:
        return False

    offsets: list[int] = []
    cursor = 0
    for text in texts:
        offsets.append(cursor)
        cursor += len(text)

    node_runs = _node_runs(paragraph)
    field_nodes = _field_nodes(texts, offsets)

    # Process matches right-to-left so that earlier matches keep valid
    # offsets: editing a later node position cannot shift earlier ones.
    changed = False
    for match in reversed(list(_PLACEHOLDER.finditer(full))):
        name = match.group(1)
        if name not in values:
            continue
        start, end = match.span()
        replacement = str(values[name])
        first_hit = True
        for index, node in enumerate(nodes):
            begin = offsets[index]
            node_end = begin + len(texts[index])
            if node_end <= start or begin >= end:
                continue
            keep_head = max(start, begin) - begin
            keep_tail = min(end, node_end) - begin
            current = texts[index]
            if first_hit:
                texts[index] = current[:keep_head] + replacement + current[keep_tail:]
                _inherit_run_format(
                    node_runs, nodes, texts, index, keep_head, keep_tail, len(current), field_nodes
                )
                first_hit = False
            else:
                texts[index] = current[:keep_head] + current[keep_tail:]
            _set_node_text(node, texts[index])
            changed = True
    return changed


def _node_runs(paragraph: ET.Element) -> dict[ET.Element, ET.Element]:
    """Map every ``<w:t>`` node to the run that owns it."""
    mapping: dict[ET.Element, ET.Element] = {}
    for run in paragraph.iter(f"{{{_WORD_NS}}}r"):
        for node in run.iter(f"{{{_WORD_NS}}}t"):
            mapping[node] = run
    return mapping


def _field_nodes(texts: list[str], offsets: list[int]) -> set[int]:
    """Node indexes that overlap any placeholder, known field or not."""
    marked: set[int] = set()
    for match in _PLACEHOLDER.finditer("".join(texts)):
        for index, text in enumerate(texts):
            begin = offsets[index]
            node_end = begin + len(text)
            if node_end <= match.start() or begin >= match.end():
                continue
            marked.add(index)
    return marked


def _inherit_run_format(
    node_runs: dict[ET.Element, ET.Element],
    nodes: list[ET.Element],
    texts: list[str],
    index: int,
    keep_head: int,
    keep_tail: int,
    original_len: int,
    field_nodes: set[int],
) -> None:
    """Make the replaced text look like the nearest real text around it."""
    if keep_head != 0 or keep_tail != original_len:
        return  # the run also carries non-placeholder text: keep its format
    run = node_runs.get(nodes[index])
    if run is None or len(list(run.iter(f"{{{_WORD_NS}}}t"))) != 1:
        return
    source = _reference_run(node_runs, nodes, texts, index, field_nodes)
    if source is None:
        return
    reference = source.find(f"{{{_WORD_NS}}}rPr")
    existing = run.find(f"{{{_WORD_NS}}}rPr")
    if existing is not None:
        run.remove(existing)
    if reference is not None:
        run.insert(0, copy.deepcopy(reference))


def _reference_run(
    node_runs: dict[ET.Element, ET.Element],
    nodes: list[ET.Element],
    texts: list[str],
    index: int,
    field_nodes: set[int],
) -> ET.Element | None:
    """Nearest non-placeholder text run: before the field first, then after."""
    for i in range(index - 1, -1, -1):
        if i in field_nodes or not texts[i].strip():
            continue
        run = node_runs.get(nodes[i])
        if run is not None:
            return run
    for i in range(index + 1, len(nodes)):
        if i in field_nodes or not texts[i].strip():
            continue
        run = node_runs.get(nodes[i])
        if run is not None:
            return run
    return None


def _set_node_text(node: ET.Element, text: str) -> None:
    node.text = text
    if text and text != text.strip():
        node.set(_XML_SPACE, "preserve")


def _serialize_document(root: ET.Element, declared: dict[str, str]) -> bytes:
    body = _inject_namespaces(ET.tostring(root, encoding="unicode"), declared)
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + body.encode("utf-8")


def _inject_namespaces(body: str, declared: dict[str, str]) -> str:
    """Restore namespace declarations that ElementTree dropped as unused.

    Prefixes referenced only by ``mc:Ignorable`` never appear in element or
    attribute names, so ElementTree omits their declarations. Word and Excel
    reject a part whose ``mc:Ignorable`` mentions an undeclared prefix.
    """
    match = _START_TAG.match(body)
    if match is None:
        return body
    tag = match.group(0)
    extra: list[str] = []
    for prefix, uri in declared.items():
        attr = "xmlns" if not prefix else f"xmlns:{prefix}"
        if f'{attr}="' not in tag:
            extra.append(f' {attr}="{uri}"')
    if not extra:
        return body
    closing = "/>" if tag.endswith("/>") else ">"
    new_tag = tag[: -len(closing)] + "".join(extra) + closing
    return new_tag + body[match.end():]


def _rewrite_zip(data: bytes, replacements: dict[str, bytes]) -> bytes:
    """Return the archive with ``replacements`` applied, other entries as-is."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            payload = replacements.get(info.filename, src.read(info.filename))
            dst.writestr(info, payload)
    return out.getvalue()
