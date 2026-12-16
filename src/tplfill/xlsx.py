"""Find and replace {{placeholder}} fields in .xlsx files.

An .xlsx file is a ZIP archive. Cell text lives in:

- ``xl/sharedStrings.xml`` (the shared string table — the usual home of
  text values, including rich entries split across ``<r>`` runs);
- worksheet parts, as inline strings (``<c t="inlineStr"><is><t>...</t></is></c>``).

Placeholders are matched on the joined text of each ``<si>``/``<is>``
entry, the same way docx paragraphs are handled. Only the standard
library is used.
"""

from __future__ import annotations

import copy
import io
import posixpath
import re
import xml.etree.ElementTree as ET
import zipfile

from .ooxml import ZIP_READ_ERRORS, decode_xml
from .placeholders import PLACEHOLDER_RE as _PLACEHOLDER

_SSML_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_OFFICE_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PACKAGE_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
_WORKBOOK_XML = "xl/workbook.xml"
_WORKBOOK_RELS = "xl/_rels/workbook.xml.rels"
_SHARED_STRINGS = "xl/sharedStrings.xml"
_WORKSHEETS = "xl/worksheets/"
_STYLES_XML = "xl/styles.xml"
_NS_DECL = re.compile(r'xmlns(?::([A-Za-z][\w.-]*))?="([^"]+)"')
_RESERVED_PREFIX = re.compile(r"ns\d+$")
_START_TAG = re.compile(r"<[^>]+>")


class XlsxError(ValueError):
    """Raised when a .xlsx file cannot be read or written back."""


def extract_placeholders(data: bytes) -> set[str]:
    """Return the set of placeholder names found in an .xlsx workbook.

    Args:
        data: Raw bytes of an .xlsx file.

    Raises:
        XlsxError: If the data is not a readable .xlsx file.
    """
    found: set[str] = set()
    for _, root, _ in _text_parts(data):
        for entry in _text_entries(root):
            for match in _PLACEHOLDER.finditer(_entry_text(entry)):
                found.add(match.group(1))
    return found


def fill(data: bytes, values: dict[str, str]) -> bytes:
    """Return new .xlsx bytes with every known placeholder replaced.

    Only fields present in ``values`` are replaced; unknown fields stay
    untouched. Parts without replacements are kept as-is, and if
    nothing is replaced anywhere the original bytes are returned
    unchanged.

    Cells that receive a value adopt the font of the nearest non-empty
    cell to their left (or right when there is none), while the rest of
    the cell style (borders, alignment, number format) is preserved.

    Args:
        data: Raw bytes of an .xlsx file.
        values: Mapping of placeholder name to its value.

    Raises:
        XlsxError: If the data is not a readable .xlsx file.
    """
    parts = _text_parts(data)
    styles_part = _read_part(data, _STYLES_XML)
    styles_root = styles_part[0] if styles_part is not None else None
    shared_strings = _shared_strings_list(parts)
    styled_parts: set[str] = set()
    if styles_root is not None:
        for part, root, _ in parts:
            if part.startswith(_WORKSHEETS) and _adjust_cell_fonts(
                root, shared_strings, styles_root, values
            ):
                styled_parts.add(part)
    replacements: dict[str, bytes] = {}
    for part, root, declared in parts:
        if _fill_entries(root, values) or part in styled_parts:
            replacements[part] = _serialize(root, declared)
    if styled_parts and styles_part is not None:
        replacements[_STYLES_XML] = _serialize(styles_part[0], styles_part[1])
    if not replacements:
        return data
    try:
        return _rewrite_zip(data, replacements)
    except ZIP_READ_ERRORS as exc:
        raise XlsxError("not a valid .xlsx: corrupt or unreadable ZIP archive") from exc


def text_blocks(data: bytes) -> list[tuple[str, str, str]]:
    """Return ``(sheet name, cell address, text)`` for every non-empty cell.

    Used by the read-only preview; the workbook is never modified.
    """
    parts = _text_parts(data)
    shared_strings = _shared_strings_list(parts)
    sheet_names = _sheet_names(data, parts)
    blocks: list[tuple[str, str, str]] = []
    for part, root, _ in parts:
        if not part.startswith(_WORKSHEETS):
            continue
        sheet = sheet_names.get(part, part.rsplit("/", 1)[-1].removesuffix(".xml"))
        for row in root.iter(f"{{{_SSML_NS}}}row"):
            for cell in row.findall(f"{{{_SSML_NS}}}c"):
                address = cell.get("r")
                text = _cell_text(cell, shared_strings)
                if address and text.strip():
                    blocks.append((sheet, address, text))
    return blocks


def _sheet_names(
    data: bytes, parts: list[tuple[str, ET.Element, dict[str, str]]]
) -> dict[str, str]:
    """Map worksheet part names to visible sheet names via workbook rels."""
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            workbook_raw = archive.read(_WORKBOOK_XML)
            names = archive.namelist()
            rels_raw = archive.read(_WORKBOOK_RELS) if _WORKBOOK_RELS in names else None
    except (KeyError, *ZIP_READ_ERRORS):
        return {}

    try:
        workbook = ET.fromstring(_decode_xml(_WORKBOOK_XML, workbook_raw))
        rels = (
            ET.fromstring(_decode_xml(_WORKBOOK_RELS, rels_raw))
            if rels_raw is not None
            else None
        )
    except (XlsxError, ET.ParseError):
        return {}

    sheets = workbook.find(f"{{{_SSML_NS}}}sheets")
    if sheets is None:
        return {}
    sheet_elements = sheets.findall(f"{{{_SSML_NS}}}sheet")
    sheet_names = [sheet.get("name") or "" for sheet in sheet_elements]
    worksheet_parts = [part for part, _, _ in parts if part.startswith(_WORKSHEETS)]

    if rels is not None:
        targets: dict[str, str] = {}
        for relation in rels.iter(f"{{{_PACKAGE_REL_NS}}}Relationship"):
            rel_id = relation.get("Id")
            target = relation.get("Target")
            if rel_id and target:
                targets[rel_id] = _normalize_part(target)
        mapping: dict[str, str] = {}
        for sheet, name in zip(sheet_elements, sheet_names):
            rel_id = sheet.get(f"{{{_OFFICE_REL_NS}}}id")
            part = targets.get(rel_id or "")
            if part and name:
                mapping[part] = name
        if mapping:
            return mapping

    return {
        part: name
        for part, name in zip(worksheet_parts, sheet_names)
        if name
    }


def _normalize_part(target: str) -> str:
    """Resolve a relationship target to a ZIP part name."""
    if target.startswith("/"):
        return posixpath.normpath(target.lstrip("/"))
    if target.startswith("xl/"):
        return posixpath.normpath(target)
    return posixpath.normpath(posixpath.join("xl", target))


def _read_part(data: bytes, name: str) -> tuple[ET.Element, dict[str, str]] | None:
    """Parse one optional workbook part with its namespace declarations."""
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            if name not in archive.namelist():
                return None
            raw = archive.read(name)
    except ZIP_READ_ERRORS as exc:
        raise XlsxError("not a valid .xlsx: corrupt or unreadable ZIP archive") from exc
    text = _decode_xml(name, raw)
    return _parse_xml_part(name, text), _declared_prefixes(text)


def _shared_strings_list(parts: list[tuple[str, ET.Element, dict[str, str]]]) -> list[str]:
    """Cell texts of the shared string table, in index order."""
    for part, root, _ in parts:
        if part == _SHARED_STRINGS:
            return [
                "".join(node.text or "" for node in entry.iter(f"{{{_SSML_NS}}}t"))
                for entry in root.findall(f"{{{_SSML_NS}}}si")
            ]
    return []


def _adjust_cell_fonts(
    root: ET.Element,
    shared_strings: list[str],
    styles_root: ET.Element,
    values: dict[str, str],
) -> bool:
    """Give filled cells the font of their nearest non-empty neighbour."""
    cell_xfs = styles_root.find(f"{{{_SSML_NS}}}cellXfs")
    if cell_xfs is None:
        return False
    xfs = cell_xfs.findall(f"{{{_SSML_NS}}}xf")
    if not xfs:
        return False
    fonts = styles_root.find(f"{{{_SSML_NS}}}fonts")
    font_count = len(fonts.findall(f"{{{_SSML_NS}}}font")) if fonts is not None else 0
    changed = False
    for row in root.iter(f"{{{_SSML_NS}}}row"):
        cells = row.findall(f"{{{_SSML_NS}}}c")
        texts = [_cell_text(cell, shared_strings) for cell in cells]
        filled = [
            "{{" in text
            and any(match.group(1) in values for match in _PLACEHOLDER.finditer(text))
            for text in texts
        ]
        for index, cell in enumerate(cells):
            if not filled[index]:
                continue
            neighbour = _neighbour_cell(cells, texts, filled, index)
            if neighbour is None:
                continue
            target_font = _font_id(neighbour, xfs)
            if target_font >= font_count or _font_id(cell, xfs) == target_font:
                continue
            new_xf = copy.deepcopy(xfs[_style_index(cell, xfs)])
            new_xf.set("fontId", str(target_font))
            new_xf.set("applyFont", "1")
            cell_xfs.append(new_xf)
            xfs.append(new_xf)
            cell.set("s", str(len(xfs) - 1))
            changed = True
    if changed:
        cell_xfs.set("count", str(len(xfs)))
    return changed


def _neighbour_cell(
    cells: list[ET.Element], texts: list[str], filled: list[bool], index: int
) -> ET.Element | None:
    """Nearest non-empty cell without a field: to the left first, then right."""
    for i in range(index - 1, -1, -1):
        if texts[i].strip() and not filled[i]:
            return cells[i]
    for i in range(index + 1, len(cells)):
        if texts[i].strip() and not filled[i]:
            return cells[i]
    return None


def _cell_text(cell: ET.Element, shared_strings: list[str]) -> str:
    """Visible text of one cell, resolved through the shared string table."""
    kind = cell.get("t")
    if kind == "s":
        value = cell.find(f"{{{_SSML_NS}}}v")
        if value is None or value.text is None:
            return ""
        try:
            return shared_strings[int(value.text)]
        except (ValueError, IndexError):
            return ""
    if kind == "inlineStr":
        return "".join(node.text or "" for node in cell.iter(f"{{{_SSML_NS}}}t"))
    value = cell.find(f"{{{_SSML_NS}}}v")
    return value.text if value is not None and value.text is not None else ""


def _style_index(cell: ET.Element, xfs: list[ET.Element]) -> int:
    """Index of the cell style in ``cellXfs``, falling back to the default."""
    raw = cell.get("s")
    if raw is None:
        return 0
    try:
        index = int(raw)
    except ValueError:
        return 0
    return index if 0 <= index < len(xfs) else 0


def _font_id(cell: ET.Element, xfs: list[ET.Element]) -> int:
    """Font index referenced by the cell style."""
    raw = xfs[_style_index(cell, xfs)].get("fontId", "0")
    try:
        return int(raw)
    except ValueError:
        return 0


def _text_parts(data: bytes) -> list[tuple[str, ET.Element, dict[str, str]]]:
    """Parsed (part name, root, namespace declarations) for text parts."""
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            names = archive.namelist()
            if _WORKBOOK_XML not in names:
                raise XlsxError("not a .xlsx file: xl/workbook.xml is missing")
            parts: list[tuple[str, ET.Element, dict[str, str]]] = []
            selected = [n for n in names if n.startswith(_WORKSHEETS) and n.endswith(".xml")]
            if _SHARED_STRINGS in names:
                selected.insert(0, _SHARED_STRINGS)
            for name in selected:
                raw = archive.read(name)
                text = _decode_xml(name, raw)
                declared = _declared_prefixes(text)
                parts.append((name, _parse_xml_part(name, text), declared))
    except ZIP_READ_ERRORS as exc:
        raise XlsxError("not a valid .xlsx: corrupt or unreadable ZIP archive") from exc
    return parts


def _decode_xml(name: str, raw: bytes) -> str:
    """Decode one XML part, converting decoding problems to XlsxError."""
    try:
        return decode_xml(raw)
    except ValueError as exc:
        raise XlsxError(f"cannot decode {name} inside the .xlsx: {exc}") from exc


def _parse_xml_part(name: str, text: str) -> ET.Element:
    for prefix, uri in _declared_prefixes(text).items():
        if _RESERVED_PREFIX.match(prefix):
            continue
        ET.register_namespace(prefix, uri)
    try:
        return ET.fromstring(text)
    except ET.ParseError as exc:
        raise XlsxError(f"corrupt {name} inside the .xlsx: {exc}") from exc


def _declared_prefixes(text: str) -> dict[str, str]:
    """Map namespace prefix to URI as declared in the XML (last one wins)."""
    result: dict[str, str] = {}
    for match in _NS_DECL.finditer(text):
        result[match.group(1) or ""] = match.group(2)
    return result


def _text_entries(root: ET.Element) -> list[ET.Element]:
    """All text containers in a part: <si> entries and inline <is> strings."""
    entries: list[ET.Element] = []
    for tag in (f"{{{_SSML_NS}}}si", f"{{{_SSML_NS}}}is"):
        entries.extend(root.iter(tag))
    return entries


def _entry_text(entry: ET.Element) -> str:
    return "".join(node.text or "" for node in entry.iter(f"{{{_SSML_NS}}}t"))


def _fill_entries(root: ET.Element, values: dict[str, str]) -> bool:
    touched = False
    for entry in _text_entries(root):
        if _fill_entry(entry, values):
            touched = True
    return touched


def _fill_entry(entry: ET.Element, values: dict[str, str]) -> bool:
    """Replace known placeholders inside one <si>/<is> entry. True on change."""
    nodes = list(entry.iter(f"{{{_SSML_NS}}}t"))
    texts = [node.text or "" for node in nodes]
    full = "".join(texts)
    if "{{" not in full:
        return False

    offsets: list[int] = []
    cursor = 0
    for text in texts:
        offsets.append(cursor)
        cursor += len(text)

    node_runs = _node_runs(entry)
    field_nodes = _field_nodes(texts, offsets)

    # Process matches right-to-left so that earlier matches keep valid
    # offsets: editing a later position cannot shift earlier ones.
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


def _node_runs(entry: ET.Element) -> dict[ET.Element, ET.Element]:
    """Map every ``<t>`` node to the rich-text run that owns it."""
    mapping: dict[ET.Element, ET.Element] = {}
    for run in entry.iter(f"{{{_SSML_NS}}}r"):
        for node in run.iter(f"{{{_SSML_NS}}}t"):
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
    if run is None or len(list(run.iter(f"{{{_SSML_NS}}}t"))) != 1:
        return
    source = _reference_run(node_runs, nodes, texts, index, field_nodes)
    if source is None:
        return
    reference = source.find(f"{{{_SSML_NS}}}rPr")
    existing = run.find(f"{{{_SSML_NS}}}rPr")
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


def _serialize(root: ET.Element, declared: dict[str, str]) -> bytes:
    body = _inject_namespaces(ET.tostring(root, encoding="unicode"), declared)
    return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + body.encode("utf-8")


def _inject_namespaces(body: str, declared: dict[str, str]) -> str:
    """Restore namespace declarations that ElementTree dropped as unused.

    Prefixes referenced only by ``mc:Ignorable`` never appear in element or
    attribute names, so ElementTree omits their declarations. Excel rejects
    a part whose ``mc:Ignorable`` mentions an undeclared prefix.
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
