#!/usr/bin/env python3
"""
ExcelFastFix cross-platform CLI (macOS / Windows / Linux, Python 3 stdlib only).

Features (mirrors src/XlsxFixCore.cs):
  - Convert XLSX inline strings (t="inlineStr") to sharedStrings (t="s")
  - Handle case/custom worksheet names and namespace-prefixed XML tags
  - Optional: unmerge merged cells and fill all cells in the range with top-left value
  - Optional: remove leading empty rows so the first non-empty row becomes row 1
  - Optional: skip top N rows (can be combined with --trim-top-empty)
"""

import argparse
import copy
import io
import os
import re
import shutil
import sys
import zipfile
import xml.etree.ElementTree as ET
from xml.sax.saxutils import quoteattr
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_XML = "http://www.w3.org/XML/1998/namespace"
CT_SHARED = "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"

MAX_FILE_BYTES = 120 * 1024 * 1024
CELL_REF_RE = re.compile(r"^\$?([A-Za-z]+)\$?(\d+)$")
SHEET_PATH_RE = re.compile(r"^xl/worksheets/[^/]+\.xml$", re.IGNORECASE)


@dataclass
class ConvertOptions:
    unmerge_fill: bool = False
    trim_top_empty: bool = False
    skip_top_rows: int = 0


@dataclass
class ConvertStats:
    inline_converted: int = 0
    unmerged_ranges: int = 0
    filled_cells: int = 0
    top_rows_removed: int = 0

    @property
    def modified(self) -> bool:
        return self.inline_converted > 0 or self.unmerged_ranges > 0 or self.top_rows_removed > 0


def local_name(tag: str) -> str:
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag


def tag_ns(tag: str) -> str:
    if tag.startswith("{") and "}" in tag:
        return tag[1 : tag.index("}")]
    return ""


def qname(ns: str, name: str) -> str:
    return f"{{{ns}}}{name}" if ns else name


def find_child(parent: Optional[ET.Element], name: str) -> Optional[ET.Element]:
    if parent is None:
        return None
    for ch in parent:
        if local_name(ch.tag) == name:
            return ch
    return None


def col_to_letters(col: int) -> str:
    chars: List[str] = []
    n = col
    while n > 0:
        n, rem = divmod(n - 1, 26)
        chars.append(chr(ord("A") + rem))
    return "".join(reversed(chars))


def parse_cell_ref(cell_ref: str) -> Optional[Tuple[int, int]]:
    if not cell_ref:
        return None
    m = CELL_REF_RE.match(cell_ref.strip())
    if not m:
        return None
    col = 0
    for ch in m.group(1).upper():
        col = col * 26 + (ord(ch) - ord("A") + 1)
    row = int(m.group(2))
    if row <= 0:
        return None
    return col, row


def parse_range(range_ref: str) -> Optional[Tuple[int, int, int, int]]:
    if not range_ref:
        return None
    parts = range_ref.strip().split(":")
    if len(parts) == 1:
        parsed = parse_cell_ref(parts[0])
        if not parsed:
            return None
        return parsed[0], parsed[1], parsed[0], parsed[1]
    if len(parts) == 2:
        p1 = parse_cell_ref(parts[0])
        p2 = parse_cell_ref(parts[1])
        if not p1 or not p2:
            return None
        c1, r1 = p1
        c2, r2 = p2
        if c1 > c2:
            c1, c2 = c2, c1
        if r1 > r2:
            r1, r2 = r2, r1
        return c1, r1, c2, r2
    return None


def shift_range_ref(range_ref: str, delta: int, clamp_all: bool) -> Optional[str]:
    parsed = parse_range(range_ref)
    if not parsed:
        return range_ref
    c1, r1, c2, r2 = parsed
    is_single = ":" not in range_ref
    nr1 = r1 - delta
    nr2 = r2 - delta
    if nr2 < 1:
        if not clamp_all:
            return None
        nr1 = 1
        nr2 = 1
    elif nr1 < 1:
        nr1 = 1
    start = f"{col_to_letters(c1)}{nr1}"
    if is_single:
        return start
    return f"{start}:{col_to_letters(c2)}{nr2}"


def extract_t_text(el: ET.Element) -> str:
    texts: List[str] = []
    any_t = False
    for desc in el.iter():
        if local_name(desc.tag) == "t":
            any_t = True
            if desc.text:
                texts.append(desc.text)
    if any_t:
        return "".join(texts)
    return "".join(el.itertext())


def parse_row_num(row_el: ET.Element, fallback: int) -> int:
    r = row_el.attrib.get("r")
    if r and r.isdigit() and int(r) > 0:
        return int(r)
    return fallback


def is_row_empty(row_el: ET.Element, si_plain_texts: List[str]) -> bool:
    for cell in row_el:
        if local_name(cell.tag) != "c":
            continue
        t = cell.attrib.get("t", "")
        if t == "s":
            v = find_child(cell, "v")
            if v is None or v.text is None:
                continue
            v_str = v.text.strip()
            if v_str.isdigit():
                idx = int(v_str)
                if 0 <= idx < len(si_plain_texts):
                    if si_plain_texts[idx].strip():
                        return False
                elif v_str:
                    return False
            elif v_str:
                return False
        elif t == "inlineStr":
            is_el = find_child(cell, "is")
            if extract_t_text(is_el if is_el is not None else cell).strip():
                return False
        else:
            f = find_child(cell, "f")
            if f is not None and f.text and f.text.strip():
                return False
            v = find_child(cell, "v")
            if v is not None and v.text and v.text.strip():
                return False
    return True


def parse_xml_with_ns(xml_bytes: bytes) -> Tuple[ET.Element, List[Tuple[str, str]]]:
    """Parse XML bytes and capture all original (prefix, uri) namespace declarations."""
    ns_list: List[Tuple[str, str]] = []
    seen = set()
    for _event, (prefix, uri) in ET.iterparse(io.BytesIO(xml_bytes), events=("start-ns",)):
        key = (prefix, uri)
        if key not in seen:
            seen.add(key)
            ns_list.append(key)
    root = ET.fromstring(xml_bytes)
    return root, ns_list


def serialize_xml(
    root: ET.Element,
    orig_ns: Optional[List[Tuple[str, str]]] = None,
    default_ns: Optional[str] = None,
) -> bytes:
    """Serialize XML while preserving original namespace prefixes and unused declarations (e.g. mc:Ignorable)."""
    ns_pairs: List[Tuple[str, str]] = list(orig_ns) if orig_ns else []
    has_default = any(prefix == "" for prefix, _ in ns_pairs)
    if default_ns and not has_default:
        ns_pairs.insert(0, ("", default_ns))

    for prefix, uri in ns_pairs:
        ET.register_namespace(prefix, uri)
    if not any(uri == NS_REL for _, uri in ns_pairs):
        ET.register_namespace("r", NS_REL)

    xml_text = ET.tostring(root, encoding="utf-8", xml_declaration=True).decode("utf-8")

    # ElementTree omits xmlns:<prefix> declarations that are not directly referenced by an element/attribute,
    # which breaks Excel sheets whose mc:Ignorable lists prefixes like x14ac/xr/xr2/xr3.
    # Re-inject any missing original declarations onto the root opening tag.
    if ns_pairs:
        m = re.match(r"^(\s*(?:<\?xml[^?]*\?>\s*)?<[^\s/>]+)((?:[^\"'>]|\"[^\"]*\"|'[^']*')*)(\s*/?>)", xml_text, re.DOTALL)
        if m:
            head, attrs, close = m.group(1), m.group(2), m.group(3)
            missing: List[str] = []
            for prefix, uri in ns_pairs:
                if prefix == "":
                    if not re.search(r'\bxmlns\s*=', attrs):
                        missing.append(f" xmlns={quoteattr(uri)}")
                else:
                    if not re.search(rf'\bxmlns:{re.escape(prefix)}\s*=', attrs):
                        missing.append(f" xmlns:{prefix}={quoteattr(uri)}")
            if missing:
                xml_text = head + attrs + "".join(missing) + close + xml_text[m.end() :]

    return xml_text.encode("utf-8")


def convert_inline_strings(
    root: ET.Element,
    sheet_ns: str,
    sst_ns: str,
    si_list: List[ET.Element],
    si_plain_texts: List[str],
    plain_index: Dict[str, int],
) -> int:
    converted = 0
    sheet_data = find_child(root, "sheetData")
    if sheet_data is None:
        return 0
    for row in sheet_data:
        if local_name(row.tag) != "row":
            continue
        for cell in row:
            if local_name(cell.tag) != "c":
                continue
            if cell.attrib.get("t") != "inlineStr":
                continue
            is_el = find_child(cell, "is")
            text = extract_t_text(is_el if is_el is not None else cell)
            if text in plain_index:
                idx = plain_index[text]
            else:
                idx = len(si_list)
                plain_index[text] = idx
                si_el = ET.Element(qname(sst_ns, "si"))
                t_el = ET.SubElement(si_el, qname(sst_ns, "t"))
                t_el.set(f"{{{NS_XML}}}space", "preserve")
                t_el.text = text
                si_list.append(si_el)
                si_plain_texts.append(text)
            cell.attrib["t"] = "s"
            for ch in list(cell):
                if local_name(ch.tag) in ("is", "v"):
                    cell.remove(ch)
            v_el = ET.SubElement(cell, qname(sheet_ns, "v"))
            v_el.text = str(idx)
            converted += 1
    return converted


def get_or_create_row(
    sheet_data: ET.Element, row_map: Dict[int, ET.Element], sheet_ns: str, row_num: int
) -> ET.Element:
    if row_num in row_map:
        return row_map[row_num]
    new_row = ET.Element(qname(sheet_ns, "row"), {"r": str(row_num)})
    insert_idx = len(sheet_data)
    prev = 0
    for i, r in enumerate(sheet_data):
        if local_name(r.tag) != "row":
            continue
        rn = parse_row_num(r, prev + 1)
        prev = rn
        if rn > row_num:
            insert_idx = i
            break
    sheet_data.insert(insert_idx, new_row)
    row_map[row_num] = new_row
    return new_row


def get_or_create_cell(row_el: ET.Element, sheet_ns: str, col: int, row_num: int) -> ET.Element:
    cell_ref = f"{col_to_letters(col)}{row_num}"
    insert_idx = len(row_el)
    for i, c in enumerate(row_el):
        if local_name(c.tag) != "c":
            continue
        r_attr = c.attrib.get("r", "")
        parsed = parse_cell_ref(r_attr)
        if not parsed:
            continue
        c_col, _ = parsed
        if c_col == col:
            return c
        if c_col > col:
            insert_idx = i
            break
    new_cell = ET.Element(qname(sheet_ns, "c"), {"r": cell_ref})
    row_el.insert(insert_idx, new_cell)
    return new_cell


def find_cell_in_row(row_el: ET.Element, col: int, row_num: int) -> Optional[ET.Element]:
    expected = f"{col_to_letters(col)}{row_num}".upper()
    for c in row_el:
        if local_name(c.tag) != "c":
            continue
        if c.attrib.get("r", "").upper() == expected:
            return c
    return None


def unmerge_and_fill(root: ET.Element, sheet_ns: str) -> Tuple[int, int]:
    merge_cells_el = find_child(root, "mergeCells")
    if merge_cells_el is None:
        return 0, 0

    refs: List[str] = []
    for mc in merge_cells_el:
        if local_name(mc.tag) == "mergeCell":
            ref = mc.attrib.get("ref", "").strip()
            if ref:
                refs.append(ref)

    if not refs:
        root.remove(merge_cells_el)
        return 0, 0

    unmerged_ranges = 0
    filled_cells = 0
    sheet_data = find_child(root, "sheetData")
    if sheet_data is not None:
        row_map: Dict[int, ET.Element] = {}
        prev = 0
        for row in sheet_data:
            if local_name(row.tag) != "row":
                continue
            rn = parse_row_num(row, prev + 1)
            prev = rn
            row_map[rn] = row

        for range_ref in refs:
            parsed = parse_range(range_ref)
            if not parsed:
                continue
            c1, r1, c2, r2 = parsed
            unmerged_ranges += 1
            if c1 == c2 and r1 == r2:
                continue

            top_row = row_map.get(r1)
            if top_row is None:
                continue
            top_cell = find_cell_in_row(top_row, c1, r1)
            if top_cell is None:
                continue

            top_type = top_cell.attrib.get("t")
            top_style = top_cell.attrib.get("s")
            top_v = find_child(top_cell, "v")
            top_is = find_child(top_cell, "is")
            has_value = (top_v is not None and bool(top_v.text)) or (top_is is not None)
            if not has_value:
                continue

            for r in range(r1, r2 + 1):
                row_el = get_or_create_row(sheet_data, row_map, sheet_ns, r)
                for c in range(c1, c2 + 1):
                    if r == r1 and c == c1:
                        continue
                    target_cell = get_or_create_cell(row_el, sheet_ns, c, r)
                    if top_type is not None:
                        target_cell.attrib["t"] = top_type
                    elif "t" in target_cell.attrib:
                        del target_cell.attrib["t"]

                    if "s" not in target_cell.attrib and top_style is not None:
                        target_cell.attrib["s"] = top_style

                    for ch in list(target_cell):
                        if local_name(ch.tag) in ("v", "is", "f"):
                            target_cell.remove(ch)

                    if top_v is not None:
                        target_cell.append(copy.deepcopy(top_v))
                    elif top_is is not None:
                        target_cell.append(copy.deepcopy(top_is))
                    filled_cells += 1
    else:
        unmerged_ranges = len(refs)

    root.remove(merge_cells_el)
    return unmerged_ranges, filled_cells


def remove_top_rows(
    root: ET.Element, skip_top_rows: int, trim_top_empty: bool, si_plain_texts: List[str]
) -> int:
    sheet_data = find_child(root, "sheetData")
    if sheet_data is None:
        return 0

    rows: List[Tuple[int, ET.Element]] = []
    prev = 0
    for row in sheet_data:
        if local_name(row.tag) != "row":
            continue
        rn = parse_row_num(row, prev + 1)
        prev = rn
        rows.append((rn, row))

    if not rows:
        return 0

    cut = max(0, skip_top_rows)
    rows_to_remove = cut

    if trim_top_empty:
        first_non_empty = -1
        for rn, row_el in rows:
            if rn <= cut:
                continue
            if not is_row_empty(row_el, si_plain_texts):
                first_non_empty = rn
                break
        if first_non_empty > 0:
            rows_to_remove = first_non_empty - 1
        else:
            rows_to_remove = cut

    if rows_to_remove <= 0:
        return 0

    any_affected = False
    for rn, row_el in rows:
        if rn <= rows_to_remove:
            sheet_data.remove(row_el)
            any_affected = True
        else:
            new_row = rn - rows_to_remove
            row_el.attrib["r"] = str(new_row)
            for cell in row_el:
                if local_name(cell.tag) != "c":
                    continue
                r_attr = cell.attrib.get("r")
                if not r_attr:
                    continue
                parsed = parse_cell_ref(r_attr)
                if parsed:
                    col, old_r = parsed
                    cell.attrib["r"] = f"{col_to_letters(col)}{old_r - rows_to_remove}"
            any_affected = True

    if not any_affected:
        return 0

    dim_el = find_child(root, "dimension")
    if dim_el is not None and "ref" in dim_el.attrib:
        shifted = shift_range_ref(dim_el.attrib["ref"], rows_to_remove, clamp_all=True)
        if shifted:
            dim_el.attrib["ref"] = shifted

    merge_cells_el = find_child(root, "mergeCells")
    if merge_cells_el is not None:
        kept = 0
        for mc in list(merge_cells_el):
            if local_name(mc.tag) != "mergeCell":
                continue
            ref = mc.attrib.get("ref")
            if not ref:
                continue
            shifted = shift_range_ref(ref, rows_to_remove, clamp_all=False)
            if shifted is None:
                merge_cells_el.remove(mc)
            else:
                mc.attrib["ref"] = shifted
                kept += 1
        if kept == 0:
            root.remove(merge_cells_el)
        elif "count" in merge_cells_el.attrib:
            merge_cells_el.attrib["count"] = str(kept)

    auto_filter_el = find_child(root, "autoFilter")
    if auto_filter_el is not None and "ref" in auto_filter_el.attrib:
        shifted = shift_range_ref(auto_filter_el.attrib["ref"], rows_to_remove, clamp_all=False)
        if shifted is None:
            root.remove(auto_filter_el)
        else:
            auto_filter_el.attrib["ref"] = shifted

    return rows_to_remove


def count_shared_string_refs(root: ET.Element) -> int:
    count = 0
    sheet_data = find_child(root, "sheetData")
    if sheet_data is None:
        return 0
    for row in sheet_data:
        if local_name(row.tag) != "row":
            continue
        for cell in row:
            if local_name(cell.tag) == "c" and cell.attrib.get("t") == "s":
                count += 1
    return count


def ensure_content_type(entries: Dict[str, bytes], ct_key: str) -> None:
    root, orig_ns = parse_xml_with_ns(entries[ct_key])
    for el in root:
        if local_name(el.tag) == "Override":
            if el.attrib.get("PartName", "").lower() == "/xl/sharedstrings.xml":
                return
    ns = tag_ns(root.tag) or NS_CT
    ov = ET.SubElement(root, qname(ns, "Override"))
    ov.set("PartName", "/xl/sharedStrings.xml")
    ov.set("ContentType", CT_SHARED)
    entries[ct_key] = serialize_xml(root, orig_ns, ns)


def ensure_workbook_relationship(entries: Dict[str, bytes], rels_key: str) -> None:
    root, orig_ns = parse_xml_with_ns(entries[rels_key])
    used_ids = set()
    for el in root:
        if local_name(el.tag) != "Relationship":
            continue
        rid = el.attrib.get("Id", "")
        if rid:
            used_ids.add(rid.lower())
        if "sharedstrings" in el.attrib.get("Type", "").lower() or "sharedstrings" in el.attrib.get("Target", "").lower():
            return
    new_id = "rIdSharedStrings"
    suffix = 2
    while new_id.lower() in used_ids:
        new_id = f"rIdSharedStrings{suffix}"
        suffix += 1
    ns = tag_ns(root.tag) or NS_PKG_REL
    rel = ET.SubElement(root, qname(ns, "Relationship"))
    rel.set("Id", new_id)
    rel.set("Type", f"{NS_REL}/sharedStrings")
    rel.set("Target", "sharedStrings.xml")
    entries[rels_key] = serialize_xml(root, orig_ns, ns)


def is_supported_openxml(path: str) -> bool:
    return os.path.splitext(path)[1].lower() in (".xlsx", ".xlsm")


def is_legacy_binary_excel(path: str) -> bool:
    return os.path.splitext(path)[1].lower() in (".xls", ".xlsb")


def convert_file(in_path: str, out_path: str, options: ConvertOptions) -> Tuple[bool, str]:
    if is_legacy_binary_excel(in_path):
        return False, "不支持老版二进制格式（.xls/.xlsb），请先用 Excel 另存为 .xlsx"

    if os.path.getsize(in_path) > MAX_FILE_BYTES:
        return False, "超过 120 MB，已跳过"

    entries: Dict[str, bytes] = {}
    actual_names: Dict[str, str] = {}
    order: List[str] = []

    try:
        with zipfile.ZipFile(in_path, "r") as zin:
            for info in zin.infolist():
                key = info.filename
                low = key.lower()
                if low not in actual_names:
                    order.append(key)
                    actual_names[low] = key
                entries[actual_names[low]] = zin.read(key)
    except Exception as exc:
        return False, f"无法读取 xlsx（可能已损坏或加密）：{exc}"

    if "[content_types].xml" not in actual_names:
        return False, "不是有效的 xlsx"

    ss_key = actual_names.get("xl/sharedstrings.xml", "xl/sharedStrings.xml")
    sst_ns = NS_MAIN
    sst_orig_ns: List[Tuple[str, str]] = []
    si_list: List[ET.Element] = []
    si_plain_texts: List[str] = []
    plain_index: Dict[str, int] = {}
    shared_strings_modified = False

    if "xl/sharedstrings.xml" in actual_names:
        ss_root, sst_orig_ns = parse_xml_with_ns(entries[ss_key])
        if tag_ns(ss_root.tag):
            sst_ns = tag_ns(ss_root.tag)
        for el in ss_root:
            if local_name(el.tag) != "si":
                continue
            plain = extract_t_text(el)
            idx = len(si_list)
            si_list.append(copy.deepcopy(el))
            si_plain_texts.append(plain)
            if plain not in plain_index:
                plain_index[plain] = idx

    stats = ConvertStats()
    total_shared_refs = 0

    for entry_name in order:
        if not SHEET_PATH_RE.match(entry_name):
            continue
        root, sheet_orig_ns = parse_xml_with_ns(entries[entry_name])
        sheet_ns = tag_ns(root.tag)
        sheet_modified = False

        inline_n = convert_inline_strings(root, sheet_ns, sst_ns, si_list, si_plain_texts, plain_index)
        if inline_n > 0:
            stats.inline_converted += inline_n
            shared_strings_modified = True
            sheet_modified = True

        if options.unmerge_fill:
            unmerged, filled = unmerge_and_fill(root, sheet_ns)
            if unmerged > 0:
                stats.unmerged_ranges += unmerged
                stats.filled_cells += filled
                sheet_modified = True

        if options.skip_top_rows > 0 or options.trim_top_empty:
            removed = remove_top_rows(root, options.skip_top_rows, options.trim_top_empty, si_plain_texts)
            if removed > 0:
                stats.top_rows_removed += removed
                sheet_modified = True

        total_shared_refs += count_shared_string_refs(root)

        if sheet_modified:
            entries[entry_name] = serialize_xml(root, sheet_orig_ns, sheet_ns or NS_MAIN)

    if not stats.modified:
        try:
            out_dir = os.path.dirname(os.path.abspath(out_path))
            if out_dir:
                os.makedirs(out_dir, exist_ok=True)
            if os.path.abspath(in_path) != os.path.abspath(out_path):
                shutil.copy2(in_path, out_path)
            return True, "无需转换，已复制"
        except Exception as exc:
            return False, f"复制失败：{exc}"

    if shared_strings_modified:
        sst_root = ET.Element(
            qname(sst_ns, "sst"),
            {"count": str(total_shared_refs), "uniqueCount": str(len(si_list))},
        )
        for si_el in si_list:
            sst_root.append(si_el)
        entries[ss_key] = serialize_xml(sst_root, sst_orig_ns, sst_ns)
        if "xl/sharedstrings.xml" not in actual_names:
            order.append(ss_key)
            actual_names["xl/sharedstrings.xml"] = ss_key

        ensure_content_type(entries, actual_names["[content_types].xml"])
        if "xl/_rels/workbook.xml.rels" in actual_names:
            ensure_workbook_relationship(entries, actual_names["xl/_rels/workbook.xml.rels"])

    out_dir = os.path.dirname(os.path.abspath(out_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)

    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name in order:
            zout.writestr(name, entries[name])

    parts: List[str] = []
    if stats.inline_converted > 0:
        parts.append(f"转换 inlineStr {stats.inline_converted} 个单元格")
    if stats.unmerged_ranges > 0:
        parts.append(f"取消合并 {stats.unmerged_ranges} 处（填充 {stats.filled_cells} 格）")
    if stats.top_rows_removed > 0:
        parts.append(f"删除顶部 {stats.top_rows_removed} 行")
    return True, "；".join(parts)


def collect_files(root_dir: str, exclude_dir: str) -> List[Tuple[str, str]]:
    results: List[Tuple[str, str]] = []
    root_abs = os.path.abspath(root_dir)
    excl_abs = os.path.abspath(exclude_dir) if exclude_dir else ""
    for cur_dir, dirnames, filenames in os.walk(root_abs):
        if excl_abs and os.path.abspath(cur_dir) == excl_abs:
            dirnames[:] = []
            continue
        dirnames[:] = [
            d for d in dirnames if not (excl_abs and os.path.abspath(os.path.join(cur_dir, d)) == excl_abs)
        ]
        for fname in sorted(filenames):
            full = os.path.join(cur_dir, fname)
            if is_supported_openxml(full) or is_legacy_binary_excel(full):
                rel = os.path.relpath(full, root_abs)
                results.append((full, rel))
    return results


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="excel_fast_fix.py",
        description="Convert XLSX inlineStr to sharedStrings and clean irregular Excel files for memoQ (macOS/Windows/Linux).",
    )
    p.add_argument("-i", "--in", dest="inputs", action="append", default=[], help="Input .xlsx/.xlsm file or folder (repeatable)")
    p.add_argument("positional_inputs", nargs="*", help="Optional positional input file(s) or folder(s)")
    p.add_argument("-o", "--out", required=True, help="Output file (single input) or output folder")
    p.add_argument("--unmerge", action="store_true", help="Unmerge merged cells and fill all cells with top-left value")
    p.add_argument("--trim-top-empty", action="store_true", help="Remove leading empty rows so first non-empty row becomes row 1")
    p.add_argument("--skip-top-rows", type=int, default=0, help="Remove top N rows before trimming (default: 0)")
    p.add_argument("--memoq-clean", action="store_true", help="Shorthand for --unmerge --trim-top-empty")
    p.add_argument("--overwrite", action="store_true", help="Overwrite existing output files")
    p.add_argument("--flat", action="store_true", help="Do not preserve subfolder structure")
    return p


def main(argv: Optional[List[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.skip_top_rows < 0:
        print("Error: --skip-top-rows must be >= 0", file=sys.stderr)
        return 2

    inputs = list(args.inputs) + list(args.positional_inputs)
    if not inputs:
        print("Error: at least one input file or folder is required (--in).", file=sys.stderr)
        return 2

    options = ConvertOptions(
        unmerge_fill=args.unmerge or args.memoq_clean,
        trim_top_empty=args.trim_top_empty or args.memoq_clean,
        skip_top_rows=args.skip_top_rows,
    )

    out_path = args.out
    # Single file input with explicit .xlsx/.xlsm output path
    if len(inputs) == 1 and os.path.isfile(inputs[0]) and is_supported_openxml(out_path):
        src = os.path.abspath(inputs[0])
        dst = os.path.abspath(out_path)
        if src == dst:
            print(f"SKIP (same as input): {src}")
            return 0
        if os.path.exists(dst) and not args.overwrite:
            print(f"SKIP (already exists, use --overwrite): {dst}")
            return 0
        ok, msg = convert_file(src, dst, options)
        print(f"{'OK' if ok else 'FAIL'}: {os.path.basename(src)} — {msg}")
        return 0 if ok else 1

    dst_dir = os.path.abspath(out_path)
    os.makedirs(dst_dir, exist_ok=True)

    pairs: List[Tuple[str, str]] = []
    for inp in inputs:
        if os.path.isfile(inp):
            full = os.path.abspath(inp)
            pairs.append((full, os.path.basename(full)))
        elif os.path.isdir(inp):
            pairs.extend(collect_files(inp, dst_dir))
        else:
            print(f"Error: input not found: {inp}", file=sys.stderr)
            return 1

    if not pairs:
        print("未找到 Excel 文件。")
        return 0

    ok_count = 0
    fail_count = 0
    skip_count = 0

    for src, rel in pairs:
        target = os.path.join(dst_dir, os.path.basename(src)) if args.flat else os.path.join(dst_dir, rel)
        if os.path.abspath(src) == os.path.abspath(target):
            skip_count += 1
            print(f"SKIP (same as input): {rel}")
            continue
        if os.path.exists(target) and not args.overwrite:
            skip_count += 1
            print(f"SKIP (exists): {rel}")
            continue
        ok, msg = convert_file(src, target, options)
        if ok:
            ok_count += 1
            print(f"OK: {rel} — {msg}")
        else:
            fail_count += 1
            print(f"FAIL: {rel} — {msg}", file=sys.stderr)

    print(f"完成：成功 {ok_count}，失败 {fail_count}，跳过 {skip_count}")
    return 1 if fail_count > 0 else 0


if __name__ == "__main__":
    sys.exit(main())
