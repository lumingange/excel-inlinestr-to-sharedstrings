#!/usr/bin/env python3
"""
Regression test suite for ExcelFastFix (Python CLI + Windows EXE when available).
Run: python3 tests/test_excel_fast_fix.py
"""

import os
import re
import subprocess
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
EXE_ZH = os.path.join(REPO, "dist", "ExcelFastFix.exe")
EXE_EN = os.path.join(REPO, "dist", "ExcelFastFix_EN.exe")
CLI_PY = os.path.join(REPO, "cli", "excel_fast_fix.py")
SAMPLE = os.path.join(REPO, "examples", "sample_inlinestr.xlsx")

RUN_EXE = sys.platform == "win32" and os.path.isfile(EXE_ZH) and os.path.isfile(EXE_EN)

BASE_CT = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"""

BASE_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"""


def ln(tag):
    return tag.split("}", 1)[1] if "}" in tag else tag


def read_sheet_info(xlsx_path, sheet_entry=None):
    with zipfile.ZipFile(xlsx_path, "r") as z:
        names = z.namelist()
        ss = []
        sst_meta = {}
        ss_entry = next((n for n in names if n.lower() == "xl/sharedstrings.xml"), None)
        if ss_entry:
            ss_root = ET.fromstring(z.read(ss_entry))
            sst_meta = dict(ss_root.attrib)
            for si in ss_root:
                if ln(si.tag) == "si":
                    ts = [d.text or "" for d in si.iter() if ln(d.tag) == "t"]
                    ss.append("".join(ts))

        if sheet_entry is None:
            sheet_entry = next(
                n for n in names if n.lower().startswith("xl/worksheets/") and n.lower().endswith(".xml")
            )
        raw_sheet_xml = z.read(sheet_entry).decode("utf-8")
        root = ET.fromstring(raw_sheet_xml.encode("utf-8"))

        dim = None
        merges = []
        grid = {}
        inline_left = 0
        for ch in root:
            if ln(ch.tag) == "dimension":
                dim = ch.attrib.get("ref")
            elif ln(ch.tag) == "mergeCells":
                for mc in ch:
                    if ln(mc.tag) == "mergeCell":
                        merges.append(mc.attrib.get("ref"))
            elif ln(ch.tag) == "sheetData":
                for row in ch:
                    if ln(row.tag) != "row":
                        continue
                    for cell in row:
                        if ln(cell.tag) != "c":
                            continue
                        ref = cell.attrib.get("r", "")
                        t = cell.attrib.get("t", "")
                        if t == "inlineStr":
                            inline_left += 1
                            val = "".join(d.text or "" for d in cell.iter() if ln(d.tag) == "t")
                        elif t == "s":
                            v = next((c for c in cell if ln(c.tag) == "v"), None)
                            idx = int(v.text) if v is not None and v.text is not None else -1
                            val = ss[idx] if 0 <= idx < len(ss) else f"<BAD:{idx}>"
                        else:
                            v = next((c for c in cell if ln(c.tag) == "v"), None)
                            val = v.text if v is not None and v.text is not None else ""
                        grid[ref] = (t, val)
        return {
            "grid": grid,
            "merges": merges,
            "dim": dim,
            "inline_left": inline_left,
            "ss_count": len(ss),
            "sst_meta": sst_meta,
            "raw_sheet_xml": raw_sheet_xml,
        }


def make_xlsx(path, files):
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, content in files.items():
            z.writestr(name, content.encode("utf-8"))


def run_cmd(cmd):
    res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    return res.returncode, res.stdout.strip(), res.stderr.strip()


def run_both(tmp, label, in_path, extra_args, use_en_exe=False):
    out_py = os.path.join(tmp, f"{label}_py.xlsx")
    rc_py, o_py, e_py = run_cmd([sys.executable, CLI_PY, "--in", in_path, "--out", out_py, "--overwrite"] + extra_args)
    assert rc_py == 0, f"[{label}] Python CLI failed: rc={rc_py} stdout={o_py} stderr={e_py}"

    out_exe = None
    if RUN_EXE:
        exe = EXE_EN if use_en_exe else EXE_ZH
        out_exe = os.path.join(tmp, f"{label}_exe.xlsx")
        rc_exe, o_exe, e_exe = run_cmd([exe, "--in", in_path, "--out", out_exe, "--overwrite"] + extra_args)
        assert rc_exe == 0, f"[{label}] Windows EXE failed: rc={rc_exe} stdout={o_exe} stderr={e_exe}"
    return out_py, out_exe


def main():
    with tempfile.TemporaryDirectory() as tmp:
        # 1. Baseline sample_inlinestr.xlsx
        out_py, out_exe = run_both(tmp, "case1_sample", SAMPLE, [])
        g_py = read_sheet_info(out_py)
        assert g_py["inline_left"] == 0
        assert g_py["ss_count"] == 16
        assert g_py["sst_meta"].get("count") == "18"
        if out_exe:
            g_exe = read_sheet_info(out_exe)
            assert g_exe["grid"] == g_py["grid"]
            assert g_exe["ss_count"] == 16 and g_exe["sst_meta"].get("count") == "18"
        print("PASS 1: baseline sample_inlinestr.xlsx")

        # 2. Excel 16 workbook with mc:Ignorable="x14ac xr xr2 xr3" (including unused prefixes xr2/xr3) + --unmerge
        case2_in = os.path.join(tmp, "case2_excel16_mc_ignorable.xlsx")
        make_xlsx(case2_in, {
            "[Content_Types].xml": BASE_CT.replace(
                "</Types>",
                '  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>\n</Types>',
            ),
            "xl/_rels/workbook.xml.rels": BASE_RELS.replace(
                "</Relationships>",
                '  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>\n</Relationships>',
            ),
            "xl/sharedStrings.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2">
  <si><t>Header</t></si>
  <si><t>MergedVal</t></si>
</sst>""",
            "xl/worksheets/sheet1.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
           xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
           mc:Ignorable="x14ac xr xr2 xr3"
           xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"
           xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
           xmlns:xr2="http://schemas.microsoft.com/office/spreadsheetml/2015/revision2"
           xmlns:xr3="http://schemas.microsoft.com/office/spreadsheetml/2016/revision3"
           xr:uid="{00000000-0001-0000-0000-000000000000}">
  <dimension ref="A1:B2"/>
  <sheetData>
    <row r="1" x14ac:dyDescent="0.25"><c r="A1" t="s"><v>0</v></c></row>
    <row r="2" x14ac:dyDescent="0.25"><c r="A2" t="s"><v>1</v></c><c r="B2"/></row>
  </sheetData>
  <mergeCells count="1"><mergeCell ref="A2:B2"/></mergeCells>
</worksheet>""",
        })
        out_py, out_exe = run_both(tmp, "case2_excel16", case2_in, ["--unmerge"])
        for label, path in [("PY", out_py)] + ([("EXE", out_exe)] if out_exe else []):
            info = read_sheet_info(path)
            xml_text = info["raw_sheet_xml"]
            assert info["merges"] == [], f"[{label}] mergeCells not removed"
            assert info["grid"] == {"A1": ("s", "Header"), "A2": ("s", "MergedVal"), "B2": ("s", "MergedVal")}
            # Verify no renamed ns0/ns1 prefixes and all mc:Ignorable prefixes remain declared
            assert not re.search(r"\bxmlns:ns\d+=", xml_text), f"[{label}] unexpected nsN prefix in:\n{xml_text}"
            for pfx in ("mc", "x14ac", "xr", "xr2", "xr3"):
                assert f"xmlns:{pfx}=" in xml_text, f"[{label}] missing xmlns:{pfx} in:\n{xml_text}"
            assert 'mc:Ignorable="x14ac xr xr2 xr3"' in xml_text, f"[{label}] mc:Ignorable altered:\n{xml_text}"
        print("PASS 2: Excel 16 mc:Ignorable + unused namespace declarations preserved (no nsN renaming)")

        # 3. Namespace-prefixed <x:...> + uppercase custom sheet + existing sharedStrings
        case3_in = os.path.join(tmp, "case3_ns_custom.xlsx")
        make_xlsx(case3_in, {
            "[Content_Types].xml": BASE_CT.replace("sheet1.xml", "SheetCustom.xml"),
            "xl/_rels/workbook.xml.rels": BASE_RELS.replace("sheet1.xml", "SheetCustom.xml"),
            "xl/sharedStrings.xml": """<?xml version="1.0" encoding="UTF-8"?>
<x:sst xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">
  <x:si><x:t>Existing</x:t></x:si>
</x:sst>""",
            "xl/worksheets/SheetCustom.xml": """<?xml version="1.0" encoding="UTF-8"?>
<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <x:sheetData>
    <x:row r="1">
      <x:c r="A1" t="s"><x:v>0</x:v></x:c>
      <x:c r="B1" t="inlineStr"><x:is><x:t>InlinePrefixed</x:t></x:is></x:c>
    </x:row>
  </x:sheetData>
</x:worksheet>""",
        })
        out_py, out_exe = run_both(tmp, "case3_ns", case3_in, [], use_en_exe=True)
        for path in [out_py] + ([out_exe] if out_exe else []):
            info = read_sheet_info(path, "xl/worksheets/SheetCustom.xml")
            assert info["inline_left"] == 0
            assert info["grid"] == {"A1": ("s", "Existing"), "B1": ("s", "InlinePrefixed")}
            assert info["sst_meta"].get("count") == "2"
        print("PASS 3: namespace-prefixed tags + custom uppercase sheet + accurate sst count")

        # 4. --memoq-clean (3 top empty rows + merged cells 1B fill + inlineStr)
        case4_in = os.path.join(tmp, "case4_irregular.xlsx")
        make_xlsx(case4_in, {
            "[Content_Types].xml": BASE_CT,
            "xl/_rels/workbook.xml.rels": BASE_RELS,
            "xl/worksheets/sheet1.xml": """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:C6"/>
  <sheetData>
    <row r="1"/>
    <row r="2"><c r="A2" t="inlineStr"><is><t>   </t></is></c></row>
    <row r="4">
      <c r="A4" t="inlineStr"><is><t>Category</t></is></c>
      <c r="B4" t="inlineStr"><is><t>zh-CN</t></is></c>
      <c r="C4" t="inlineStr"><is><t>en-US</t></is></c>
    </row>
    <row r="5">
      <c r="A5" t="inlineStr"><is><t>UI</t></is></c>
      <c r="B5" t="inlineStr"><is><t>确定</t></is></c>
      <c r="C5"/>
    </row>
    <row r="6">
      <c r="A6"/>
      <c r="B6" t="inlineStr"><is><t>取消</t></is></c>
      <c r="C6" t="inlineStr"><is><t>Cancel</t></is></c>
    </row>
  </sheetData>
  <mergeCells count="2">
    <mergeCell ref="A5:A6"/>
    <mergeCell ref="B5:C5"/>
  </mergeCells>
</worksheet>""",
        })
        out_py, out_exe = run_both(tmp, "case4_clean", case4_in, ["--memoq-clean"])
        expected4 = {
            "A1": ("s", "Category"), "B1": ("s", "zh-CN"), "C1": ("s", "en-US"),
            "A2": ("s", "UI"),       "B2": ("s", "确定"),   "C2": ("s", "确定"),
            "A3": ("s", "UI"),       "B3": ("s", "取消"),   "C3": ("s", "Cancel"),
        }
        for path in [out_py] + ([out_exe] if out_exe else []):
            info = read_sheet_info(path)
            assert info["merges"] == []
            assert info["dim"] == "A1:C3"
            assert info["grid"] == expected4
        print("PASS 4: --memoq-clean (unmerge 1B fill + trim 3 top empty rows + dimension shift)")

        # 5. Top banner (row 1) + blank row (row 2) + header (row 3) with --skip-top-rows 1 --trim-top-empty
        case5_in = os.path.join(tmp, "case5_banner.xlsx")
        make_xlsx(case5_in, {
            "[Content_Types].xml": BASE_CT,
            "xl/_rels/workbook.xml.rels": BASE_RELS,
            "xl/worksheets/sheet1.xml": """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:B4"/>
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>产品文案表（请勿修改）</t></is></c></row>
    <row r="2"/>
    <row r="3">
      <c r="A3" t="inlineStr"><is><t>zh-CN</t></is></c>
      <c r="B3" t="inlineStr"><is><t>en-US</t></is></c>
    </row>
    <row r="4">
      <c r="A4" t="inlineStr"><is><t>你好</t></is></c>
      <c r="B4" t="inlineStr"><is><t>Hello</t></is></c>
    </row>
  </sheetData>
</worksheet>""",
        })
        out_py, out_exe = run_both(tmp, "case5_banner", case5_in, ["--skip-top-rows", "1", "--trim-top-empty"])
        expected5 = {"A1": ("s", "zh-CN"), "B1": ("s", "en-US"), "A2": ("s", "你好"), "B2": ("s", "Hello")}
        for path in [out_py] + ([out_exe] if out_exe else []):
            info = read_sheet_info(path)
            assert info["grid"] == expected5 and info["dim"] == "A1:B2"
        print("PASS 5: --skip-top-rows 1 --trim-top-empty (banner + blank row removed)")

        # 6. Omitted leading rows in XML (first <row> is r="4"): --skip-top-rows 2 shifts by Excel row number
        case6_in = os.path.join(tmp, "case6_omitted_rows.xlsx")
        make_xlsx(case6_in, {
            "[Content_Types].xml": BASE_CT,
            "xl/_rels/workbook.xml.rels": BASE_RELS,
            "xl/worksheets/sheet1.xml": """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A4:B5"/>
  <sheetData>
    <row r="4">
      <c r="A4" t="inlineStr"><is><t>zh-CN</t></is></c>
      <c r="B4" t="inlineStr"><is><t>en-US</t></is></c>
    </row>
    <row r="5">
      <c r="A5" t="inlineStr"><is><t>保存</t></is></c>
      <c r="B5" t="inlineStr"><is><t>Save</t></is></c>
    </row>
  </sheetData>
</worksheet>""",
        })
        out_py, out_exe = run_both(tmp, "case6_omitted", case6_in, ["--skip-top-rows", "2"])
        expected6 = {"A2": ("s", "zh-CN"), "B2": ("s", "en-US"), "A3": ("s", "保存"), "B3": ("s", "Save")}
        for path in [out_py] + ([out_exe] if out_exe else []):
            info = read_sheet_info(path)
            assert info["grid"] == expected6 and info["dim"] == "A2:B3"
        print("PASS 6: --skip-top-rows 2 on omitted leading rows (shifts by Excel row number: row 4 -> row 2)")

        # 7. Legacy .xls rejection
        xls_in = os.path.join(tmp, "legacy.xls")
        with open(xls_in, "wb") as f:
            f.write(b"dummy legacy xls")
        rc_py, _, _ = run_cmd([sys.executable, CLI_PY, "--in", xls_in, "--out", os.path.join(tmp, "out_xls_py")])
        assert rc_py != 0
        if RUN_EXE:
            rc_exe, _, _ = run_cmd([EXE_ZH, "--in", xls_in, "--out", os.path.join(tmp, "out_xls_exe")])
            assert rc_exe != 0
        print("PASS 7: legacy .xls cleanly rejected")

    print(f"ALL 7 REGRESSION TESTS PASSED (Python CLI{' + Windows EXE' if RUN_EXE else ''})!")


if __name__ == "__main__":
    main()
