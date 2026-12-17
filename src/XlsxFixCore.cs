using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace ExcelFastFix
{
    public class ConvertOptions
    {
        public bool UnmergeFill = false;
        public bool TrimTopEmptyRows = false;
        public int SkipTopRows = 0;
        public bool English = false;
    }

    public class ConvertStats
    {
        public int InlineCellsConverted = 0;
        public int MergedRangesUnmerged = 0;
        public int MergedCellsFilled = 0;
        public int TopRowsRemoved = 0;
        public bool Modified
        {
            get { return InlineCellsConverted > 0 || MergedRangesUnmerged > 0 || TopRowsRemoved > 0; }
        }
    }

    internal static class XlsxFix
    {
        private const string NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string CT_SHARED = "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml";
        private static readonly XNamespace XmlNs = "http://www.w3.org/XML/1998/namespace";

        private static readonly Regex CellRefRx = new Regex(@"^([A-Za-z]+)(\d+)$", RegexOptions.Compiled);
        private static readonly Regex SheetPathRx = new Regex(@"^xl/worksheets/[^/]+\.xml$", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        public static bool IsSupportedOpenXml(string path)
        {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            return ext == ".xlsx" || ext == ".xlsm";
        }

        public static bool IsLegacyBinaryExcel(string path)
        {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            return ext == ".xls" || ext == ".xlsb";
        }

        public static bool Convert(string inPath, string outPath, out string msg)
        {
            return Convert(inPath, outPath, new ConvertOptions(), out msg);
        }

        public static bool Convert(string inPath, string outPath, ConvertOptions options, out string msg)
        {
            if (options == null) options = new ConvertOptions();
            bool en = options.English;
            msg = "";

            if (IsLegacyBinaryExcel(inPath))
            {
                msg = en
                    ? "Legacy binary Excel (.xls/.xlsb) is not supported; save as .xlsx first"
                    : "不支持老版二进制格式（.xls/.xlsb），请先用 Excel 另存为 .xlsx";
                return false;
            }

            if (new FileInfo(inPath).Length > 120L * 1024 * 1024)
            {
                msg = en ? "Over 120 MB, skipped" : "超过 120 MB，已跳过";
                return false;
            }

            Dictionary<string, byte[]> entries = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, string> actualNames = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            List<string> order = new List<string>();

            try
            {
                using (FileStream fs = File.OpenRead(inPath))
                using (ZipArchive zin = new ZipArchive(fs, ZipArchiveMode.Read))
                {
                    foreach (ZipArchiveEntry e in zin.Entries)
                    {
                        using (Stream s = e.Open())
                        using (MemoryStream ms = new MemoryStream())
                        {
                            s.CopyTo(ms);
                            string key = e.FullName;
                            if (!entries.ContainsKey(key)) order.Add(key);
                            entries[key] = ms.ToArray();
                            actualNames[key] = key;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                msg = (en ? "Invalid or encrypted xlsx: " : "无法读取 xlsx（可能已损坏或加密）：") + ex.Message;
                return false;
            }

            if (!entries.ContainsKey("[Content_Types].xml"))
            {
                msg = en ? "Not a valid xlsx" : "不是有效的 xlsx";
                return false;
            }

            // Load existing sharedStrings.xml if present
            string ssKey = actualNames.ContainsKey("xl/sharedStrings.xml") ? actualNames["xl/sharedStrings.xml"] : "xl/sharedStrings.xml";
            XNamespace sstNs = NS_MAIN;
            List<XElement> siList = new List<XElement>();
            List<string> siPlainTexts = new List<string>();
            Dictionary<string, int> plainIndex = new Dictionary<string, int>(StringComparer.Ordinal);
            bool sharedStringsModified = false;

            if (entries.ContainsKey(ssKey))
            {
                XDocument ssDoc = LoadXml(entries[ssKey]);
                if (ssDoc.Root != null)
                {
                    if (!string.IsNullOrEmpty(ssDoc.Root.Name.NamespaceName))
                        sstNs = ssDoc.Root.Name.Namespace;
                    foreach (XElement siEl in ssDoc.Root.Elements())
                    {
                        if (siEl.Name.LocalName != "si") continue;
                        string plain = ExtractSiPlainText(siEl);
                        int idx = siList.Count;
                        siList.Add(new XElement(siEl));
                        siPlainTexts.Add(plain);
                        if (!plainIndex.ContainsKey(plain))
                            plainIndex[plain] = idx;
                    }
                }
            }

            ConvertStats stats = new ConvertStats();
            int totalSharedRefs = 0;

            foreach (string entryName in order)
            {
                if (!SheetPathRx.IsMatch(entryName)) continue;

                XDocument doc = LoadXml(entries[entryName]);
                if (doc.Root == null) continue;

                bool sheetModified = false;
                XNamespace sheetNs = doc.Root.Name.Namespace;

                // 1. Convert inlineStr -> sharedStrings
                int sheetInline = ConvertInlineStrings(doc.Root, sheetNs, sstNs, siList, siPlainTexts, plainIndex);
                if (sheetInline > 0)
                {
                    stats.InlineCellsConverted += sheetInline;
                    sharedStringsModified = true;
                    sheetModified = true;
                }

                // 2. Unmerge cells and fill all cells in range with top-left value (1B)
                if (options.UnmergeFill)
                {
                    int unmerged, filled;
                    UnmergeAndFill(doc.Root, sheetNs, out unmerged, out filled);
                    if (unmerged > 0)
                    {
                        stats.MergedRangesUnmerged += unmerged;
                        stats.MergedCellsFilled += filled;
                        sheetModified = true;
                    }
                }

                // 3. Remove top invalid rows (skip N rows and/or trim leading empty rows)
                if (options.SkipTopRows > 0 || options.TrimTopEmptyRows)
                {
                    int removed = RemoveTopRows(doc.Root, options.SkipTopRows, options.TrimTopEmptyRows, siPlainTexts);
                    if (removed > 0)
                    {
                        stats.TopRowsRemoved += removed;
                        sheetModified = true;
                    }
                }

                // Count total t="s" references in this sheet for accurate <sst count="...">
                totalSharedRefs += CountSharedStringRefs(doc.Root);

                if (sheetModified)
                {
                    entries[entryName] = SaveXml(doc);
                }
            }

            if (!stats.Modified)
            {
                try
                {
                    if (!string.Equals(Path.GetFullPath(inPath), Path.GetFullPath(outPath), StringComparison.OrdinalIgnoreCase))
                    {
                        if (File.Exists(outPath)) File.Delete(outPath);
                        File.Copy(inPath, outPath, true);
                    }
                    msg = en ? "No changes needed, copied" : "无需转换，已复制";
                    return true;
                }
                catch (Exception ex)
                {
                    msg = (en ? "Copy failed: " : "复制失败：") + ex.Message;
                    return false;
                }
            }

            // Rebuild sharedStrings.xml if inlineStr were converted
            if (sharedStringsModified)
            {
                XElement sstRoot = new XElement(sstNs + "sst",
                    new XAttribute("count", totalSharedRefs),
                    new XAttribute("uniqueCount", siList.Count));
                foreach (XElement siEl in siList) sstRoot.Add(siEl);
                XDocument sstDoc = new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), sstRoot);
                entries[ssKey] = SaveXml(sstDoc);
                if (!actualNames.ContainsKey("xl/sharedStrings.xml"))
                {
                    order.Add(ssKey);
                    actualNames["xl/sharedStrings.xml"] = ssKey;
                }

                EnsureContentType(entries, actualNames["[Content_Types].xml"]);
                if (actualNames.ContainsKey("xl/_rels/workbook.xml.rels"))
                {
                    EnsureWorkbookRelationship(entries, actualNames["xl/_rels/workbook.xml.rels"]);
                }
            }

            string outDir = Path.GetDirectoryName(outPath);
            if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                Directory.CreateDirectory(outDir);

            if (File.Exists(outPath)) File.Delete(outPath);
            using (FileStream fo = File.Create(outPath))
            using (ZipArchive zout = new ZipArchive(fo, ZipArchiveMode.Create))
            {
                foreach (string name in order)
                {
                    ZipArchiveEntry e = zout.CreateEntry(name, CompressionLevel.Optimal);
                    using (Stream s = e.Open())
                    {
                        byte[] d = entries[name];
                        s.Write(d, 0, d.Length);
                    }
                }
            }

            msg = FormatSummary(stats, en);
            return true;
        }

        private static string FormatSummary(ConvertStats st, bool en)
        {
            List<string> parts = new List<string>();
            if (st.InlineCellsConverted > 0)
                parts.Add(en
                    ? string.Format("converted {0} inlineStr cells", st.InlineCellsConverted)
                    : string.Format("转换 inlineStr {0} 个单元格", st.InlineCellsConverted));
            if (st.MergedRangesUnmerged > 0)
                parts.Add(en
                    ? string.Format("unmerged {0} ranges (filled {1} cells)", st.MergedRangesUnmerged, st.MergedCellsFilled)
                    : string.Format("取消合并 {0} 处（填充 {1} 格）", st.MergedRangesUnmerged, st.MergedCellsFilled));
            if (st.TopRowsRemoved > 0)
                parts.Add(en
                    ? string.Format("removed {0} top rows", st.TopRowsRemoved)
                    : string.Format("删除顶部 {0} 行", st.TopRowsRemoved));
            return string.Join(en ? "; " : "；", parts.ToArray());
        }

        private static int ConvertInlineStrings(
            XElement root,
            XNamespace sheetNs,
            XNamespace sstNs,
            List<XElement> siList,
            List<string> siPlainTexts,
            Dictionary<string, int> plainIndex)
        {
            int converted = 0;
            XElement sheetData = FindChild(root, "sheetData");
            if (sheetData == null) return 0;

            foreach (XElement row in sheetData.Elements())
            {
                if (row.Name.LocalName != "row") continue;
                foreach (XElement cell in row.Elements())
                {
                    if (cell.Name.LocalName != "c") continue;
                    XAttribute tAttr = cell.Attribute("t");
                    if (tAttr == null || !string.Equals(tAttr.Value, "inlineStr", StringComparison.Ordinal))
                        continue;

                    string text = ExtractCellInlineText(cell);
                    int idx;
                    if (!plainIndex.TryGetValue(text, out idx))
                    {
                        idx = siList.Count;
                        plainIndex[text] = idx;
                        XElement tEl = new XElement(sstNs + "t", text);
                        tEl.SetAttributeValue(XmlNs + "space", "preserve");
                        siList.Add(new XElement(sstNs + "si", tEl));
                        siPlainTexts.Add(text);
                    }

                    tAttr.Value = "s";
                    List<XElement> toRemove = new List<XElement>();
                    foreach (XElement ch in cell.Elements())
                    {
                        if (ch.Name.LocalName == "is" || ch.Name.LocalName == "v")
                            toRemove.Add(ch);
                    }
                    foreach (XElement ch in toRemove) ch.Remove();
                    cell.Add(new XElement(sheetNs + "v", idx.ToString()));
                    converted++;
                }
            }
            return converted;
        }

        private static void UnmergeAndFill(XElement root, XNamespace sheetNs, out int unmergedRanges, out int filledCells)
        {
            unmergedRanges = 0;
            filledCells = 0;

            XElement mergeCellsEl = FindChild(root, "mergeCells");
            if (mergeCellsEl == null) return;

            XElement sheetData = FindChild(root, "sheetData");
            List<string> refs = new List<string>();
            foreach (XElement mc in mergeCellsEl.Elements())
            {
                if (mc.Name.LocalName != "mergeCell") continue;
                XAttribute refAttr = mc.Attribute("ref");
                if (refAttr != null && !string.IsNullOrEmpty(refAttr.Value))
                    refs.Add(refAttr.Value.Trim());
            }

            if (refs.Count == 0)
            {
                mergeCellsEl.Remove();
                return;
            }

            if (sheetData != null)
            {
                // Build row index map for fast lookup and insertion
                Dictionary<int, XElement> rowMap = new Dictionary<int, XElement>();
                int prevRowNum = 0;
                foreach (XElement row in sheetData.Elements())
                {
                    if (row.Name.LocalName != "row") continue;
                    int rn = ParseRowNum(row, prevRowNum + 1);
                    prevRowNum = rn;
                    rowMap[rn] = row;
                }

                foreach (string rangeRef in refs)
                {
                    int c1, r1, c2, r2;
                    if (!ParseRange(rangeRef, out c1, out r1, out c2, out r2)) continue;
                    unmergedRanges++;

                    if (c1 == c2 && r1 == r2) continue;

                    XElement topRow;
                    if (!rowMap.TryGetValue(r1, out topRow)) continue;
                    XElement topCell = FindCellInRow(topRow, c1, r1);
                    if (topCell == null) continue;

                    XAttribute topType = topCell.Attribute("t");
                    XAttribute topStyle = topCell.Attribute("s");
                    XElement topV = FindChild(topCell, "v");
                    XElement topIs = FindChild(topCell, "is");
                    bool hasValue = (topV != null && !string.IsNullOrEmpty(topV.Value)) || (topIs != null);
                    if (!hasValue) continue;

                    for (int r = r1; r <= r2; r++)
                    {
                        XElement rowEl = GetOrCreateRow(sheetData, rowMap, sheetNs, r);
                        for (int c = c1; c <= c2; c++)
                        {
                            if (r == r1 && c == c1) continue;
                            XElement targetCell = GetOrCreateCell(rowEl, sheetNs, c, r);

                            // Copy type & value from top-left cell (skip <f> to avoid broken relative formulas)
                            if (topType != null)
                                targetCell.SetAttributeValue("t", topType.Value);
                            else
                                targetCell.SetAttributeValue("t", null);

                            if (targetCell.Attribute("s") == null && topStyle != null)
                                targetCell.SetAttributeValue("s", topStyle.Value);

                            List<XElement> oldChildren = new List<XElement>();
                            foreach (XElement ch in targetCell.Elements())
                            {
                                string ln = ch.Name.LocalName;
                                if (ln == "v" || ln == "is" || ln == "f") oldChildren.Add(ch);
                            }
                            foreach (XElement ch in oldChildren) ch.Remove();

                            if (topV != null)
                                targetCell.Add(new XElement(topV));
                            else if (topIs != null)
                                targetCell.Add(new XElement(topIs));

                            filledCells++;
                        }
                    }
                }
            }
            else
            {
                unmergedRanges = refs.Count;
            }

            mergeCellsEl.Remove();
        }

        private static int RemoveTopRows(XElement root, int skipTopRows, bool trimTopEmptyRows, List<string> siPlainTexts)
        {
            XElement sheetData = FindChild(root, "sheetData");
            if (sheetData == null) return 0;

            List<XElement> rows = new List<XElement>();
            List<int> rowNums = new List<int>();
            int prevRowNum = 0;
            foreach (XElement row in sheetData.Elements())
            {
                if (row.Name.LocalName != "row") continue;
                int rn = ParseRowNum(row, prevRowNum + 1);
                prevRowNum = rn;
                rows.Add(row);
                rowNums.Add(rn);
            }

            if (rows.Count == 0) return 0;

            int cut = skipTopRows > 0 ? skipTopRows : 0;
            int rowsToRemove = cut;

            if (trimTopEmptyRows)
            {
                int firstNonEmpty = -1;
                for (int i = 0; i < rows.Count; i++)
                {
                    if (rowNums[i] <= cut) continue;
                    if (!IsRowEmpty(rows[i], siPlainTexts))
                    {
                        firstNonEmpty = rowNums[i];
                        break;
                    }
                }

                if (firstNonEmpty > 0)
                {
                    rowsToRemove = firstNonEmpty - 1;
                }
                else
                {
                    rowsToRemove = cut;
                }
            }

            if (rowsToRemove <= 0) return 0;

            // Check if anything is actually affected (either a row removed or a row shifted)
            bool anyAffected = false;
            for (int i = 0; i < rows.Count; i++)
            {
                if (rowNums[i] <= rowsToRemove)
                {
                    rows[i].Remove();
                    anyAffected = true;
                }
                else
                {
                    int newRow = rowNums[i] - rowsToRemove;
                    rows[i].SetAttributeValue("r", newRow.ToString());
                    foreach (XElement cell in rows[i].Elements())
                    {
                        if (cell.Name.LocalName != "c") continue;
                        XAttribute rAttr = cell.Attribute("r");
                        if (rAttr == null) continue;
                        int col, oldR;
                        if (ParseCellRef(rAttr.Value, out col, out oldR))
                        {
                            rAttr.Value = ColToLetters(col) + (oldR - rowsToRemove).ToString();
                        }
                    }
                    anyAffected = true;
                }
            }

            if (!anyAffected) return 0;

            // Update <dimension ref="..."/>
            XElement dimEl = FindChild(root, "dimension");
            if (dimEl != null)
            {
                XAttribute refAttr = dimEl.Attribute("ref");
                if (refAttr != null)
                {
                    string shifted = ShiftRangeRef(refAttr.Value, rowsToRemove, true);
                    if (shifted != null) refAttr.Value = shifted;
                }
            }

            // Update <mergeCells> if still present (when UnmergeFill is false)
            XElement mergeCellsEl = FindChild(root, "mergeCells");
            if (mergeCellsEl != null)
            {
                List<XElement> toRemove = new List<XElement>();
                int kept = 0;
                foreach (XElement mc in mergeCellsEl.Elements())
                {
                    if (mc.Name.LocalName != "mergeCell") continue;
                    XAttribute refAttr = mc.Attribute("ref");
                    if (refAttr == null) continue;
                    string shifted = ShiftRangeRef(refAttr.Value, rowsToRemove, false);
                    if (shifted == null)
                        toRemove.Add(mc);
                    else
                    {
                        refAttr.Value = shifted;
                        kept++;
                    }
                }
                foreach (XElement mc in toRemove) mc.Remove();
                if (kept == 0)
                    mergeCellsEl.Remove();
                else if (mergeCellsEl.Attribute("count") != null)
                    mergeCellsEl.SetAttributeValue("count", kept.ToString());
            }

            // Update <autoFilter ref="..."/>
            XElement autoFilterEl = FindChild(root, "autoFilter");
            if (autoFilterEl != null)
            {
                XAttribute refAttr = autoFilterEl.Attribute("ref");
                if (refAttr != null)
                {
                    string shifted = ShiftRangeRef(refAttr.Value, rowsToRemove, false);
                    if (shifted == null) autoFilterEl.Remove();
                    else refAttr.Value = shifted;
                }
            }

            return rowsToRemove;
        }

        private static bool IsRowEmpty(XElement row, List<string> siPlainTexts)
        {
            foreach (XElement cell in row.Elements())
            {
                if (cell.Name.LocalName != "c") continue;
                XAttribute tAttr = cell.Attribute("t");
                string t = tAttr != null ? tAttr.Value : "";

                if (t == "s")
                {
                    XElement v = FindChild(cell, "v");
                    if (v == null) continue;
                    int idx;
                    if (int.TryParse(v.Value.Trim(), out idx) && idx >= 0 && idx < siPlainTexts.Count)
                    {
                        if (!string.IsNullOrWhiteSpace(siPlainTexts[idx])) return false;
                    }
                    else if (!string.IsNullOrWhiteSpace(v.Value))
                    {
                        return false;
                    }
                }
                else if (t == "inlineStr")
                {
                    if (!string.IsNullOrWhiteSpace(ExtractCellInlineText(cell))) return false;
                }
                else
                {
                    XElement f = FindChild(cell, "f");
                    if (f != null && !string.IsNullOrWhiteSpace(f.Value)) return false;
                    XElement v = FindChild(cell, "v");
                    if (v != null && !string.IsNullOrWhiteSpace(v.Value)) return false;
                }
            }
            return true;
        }

        private static int CountSharedStringRefs(XElement root)
        {
            int count = 0;
            XElement sheetData = FindChild(root, "sheetData");
            if (sheetData == null) return 0;
            foreach (XElement row in sheetData.Elements())
            {
                if (row.Name.LocalName != "row") continue;
                foreach (XElement cell in row.Elements())
                {
                    if (cell.Name.LocalName != "c") continue;
                    XAttribute t = cell.Attribute("t");
                    if (t != null && t.Value == "s") count++;
                }
            }
            return count;
        }

        private static void EnsureContentType(Dictionary<string, byte[]> entries, string ctKey)
        {
            XDocument doc = LoadXml(entries[ctKey]);
            if (doc.Root == null) return;
            foreach (XElement el in doc.Root.Elements())
            {
                if (el.Name.LocalName == "Override")
                {
                    XAttribute pn = el.Attribute("PartName");
                    if (pn != null && string.Equals(pn.Value, "/xl/sharedStrings.xml", StringComparison.OrdinalIgnoreCase))
                        return;
                }
            }
            XNamespace ns = doc.Root.Name.Namespace;
            doc.Root.Add(new XElement(ns + "Override",
                new XAttribute("PartName", "/xl/sharedStrings.xml"),
                new XAttribute("ContentType", CT_SHARED)));
            entries[ctKey] = SaveXml(doc);
        }

        private static void EnsureWorkbookRelationship(Dictionary<string, byte[]> entries, string relsKey)
        {
            XDocument doc = LoadXml(entries[relsKey]);
            if (doc.Root == null) return;

            HashSet<string> usedIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (XElement el in doc.Root.Elements())
            {
                if (el.Name.LocalName != "Relationship") continue;
                XAttribute idAttr = el.Attribute("Id");
                if (idAttr != null) usedIds.Add(idAttr.Value);

                XAttribute typeAttr = el.Attribute("Type");
                XAttribute targetAttr = el.Attribute("Target");
                if ((typeAttr != null && typeAttr.Value.IndexOf("sharedStrings", StringComparison.OrdinalIgnoreCase) >= 0) ||
                    (targetAttr != null && targetAttr.Value.IndexOf("sharedStrings", StringComparison.OrdinalIgnoreCase) >= 0))
                {
                    return;
                }
            }

            string newId = "rIdSharedStrings";
            int suffix = 2;
            while (usedIds.Contains(newId))
            {
                newId = "rIdSharedStrings" + suffix.ToString();
                suffix++;
            }

            XNamespace ns = doc.Root.Name.Namespace;
            doc.Root.Add(new XElement(ns + "Relationship",
                new XAttribute("Id", newId),
                new XAttribute("Type", NS_REL + "/sharedStrings"),
                new XAttribute("Target", "sharedStrings.xml")));
            entries[relsKey] = SaveXml(doc);
        }

        private static string ExtractSiPlainText(XElement siEl)
        {
            StringBuilder sb = new StringBuilder();
            bool anyT = false;
            foreach (XElement desc in siEl.Descendants())
            {
                if (desc.Name.LocalName == "t")
                {
                    sb.Append(desc.Value);
                    anyT = true;
                }
            }
            return anyT ? sb.ToString() : siEl.Value;
        }

        private static string ExtractCellInlineText(XElement cell)
        {
            XElement isEl = FindChild(cell, "is");
            XElement target = isEl ?? cell;
            StringBuilder sb = new StringBuilder();
            bool anyT = false;
            foreach (XElement desc in target.Descendants())
            {
                if (desc.Name.LocalName == "t")
                {
                    sb.Append(desc.Value);
                    anyT = true;
                }
            }
            return anyT ? sb.ToString() : target.Value;
        }

        private static XElement FindChild(XElement parent, string localName)
        {
            if (parent == null) return null;
            foreach (XElement el in parent.Elements())
            {
                if (el.Name.LocalName == localName) return el;
            }
            return null;
        }

        private static int ParseRowNum(XElement row, int fallback)
        {
            XAttribute rAttr = row.Attribute("r");
            int n;
            if (rAttr != null && int.TryParse(rAttr.Value, out n) && n > 0) return n;
            return fallback;
        }

        private static XElement FindCellInRow(XElement row, int col, int rowNum)
        {
            string expected = ColToLetters(col) + rowNum.ToString();
            foreach (XElement c in row.Elements())
            {
                if (c.Name.LocalName != "c") continue;
                XAttribute rAttr = c.Attribute("r");
                if (rAttr != null && string.Equals(rAttr.Value, expected, StringComparison.OrdinalIgnoreCase))
                    return c;
            }
            return null;
        }

        private static XElement GetOrCreateRow(XElement sheetData, Dictionary<int, XElement> rowMap, XNamespace ns, int rowNum)
        {
            XElement existing;
            if (rowMap.TryGetValue(rowNum, out existing)) return existing;

            XElement newRow = new XElement(ns + "row", new XAttribute("r", rowNum.ToString()));
            XElement insertBefore = null;
            int prev = 0;
            foreach (XElement r in sheetData.Elements())
            {
                if (r.Name.LocalName != "row") continue;
                int rn = ParseRowNum(r, prev + 1);
                prev = rn;
                if (rn > rowNum)
                {
                    insertBefore = r;
                    break;
                }
            }
            if (insertBefore != null) insertBefore.AddBeforeSelf(newRow);
            else sheetData.Add(newRow);
            rowMap[rowNum] = newRow;
            return newRow;
        }

        private static XElement GetOrCreateCell(XElement rowEl, XNamespace ns, int col, int rowNum)
        {
            string cellRef = ColToLetters(col) + rowNum.ToString();
            XElement insertBefore = null;
            foreach (XElement c in rowEl.Elements())
            {
                if (c.Name.LocalName != "c") continue;
                XAttribute rAttr = c.Attribute("r");
                if (rAttr == null) continue;
                int cCol, cRow;
                if (!ParseCellRef(rAttr.Value, out cCol, out cRow)) continue;
                if (cCol == col) return c;
                if (cCol > col)
                {
                    insertBefore = c;
                    break;
                }
            }
            XElement newCell = new XElement(ns + "c", new XAttribute("r", cellRef));
            if (insertBefore != null) insertBefore.AddBeforeSelf(newCell);
            else rowEl.Add(newCell);
            return newCell;
        }

        private static bool ParseCellRef(string cellRef, out int col, out int row)
        {
            col = 0; row = 0;
            if (string.IsNullOrEmpty(cellRef)) return false;
            Match m = CellRefRx.Match(cellRef.Trim());
            if (!m.Success) return false;
            string letters = m.Groups[1].Value.ToUpperInvariant();
            int c = 0;
            for (int i = 0; i < letters.Length; i++)
                c = c * 26 + (letters[i] - 'A' + 1);
            int r;
            if (!int.TryParse(m.Groups[2].Value, out r) || r <= 0) return false;
            col = c; row = r;
            return true;
        }

        private static bool ParseRange(string rangeRef, out int c1, out int r1, out int c2, out int r2)
        {
            c1 = r1 = c2 = r2 = 0;
            if (string.IsNullOrEmpty(rangeRef)) return false;
            string[] parts = rangeRef.Split(':');
            if (parts.Length == 1)
            {
                if (!ParseCellRef(parts[0], out c1, out r1)) return false;
                c2 = c1; r2 = r1;
                return true;
            }
            if (parts.Length == 2)
            {
                if (!ParseCellRef(parts[0], out c1, out r1)) return false;
                if (!ParseCellRef(parts[1], out c2, out r2)) return false;
                if (c1 > c2) { int t = c1; c1 = c2; c2 = t; }
                if (r1 > r2) { int t = r1; r1 = r2; r2 = t; }
                return true;
            }
            return false;
        }

        private static string ShiftRangeRef(string rangeRef, int delta, bool clampAll)
        {
            int c1, r1, c2, r2;
            if (!ParseRange(rangeRef, out c1, out r1, out c2, out r2)) return rangeRef;
            bool isSingle = rangeRef.IndexOf(':') < 0;

            int nr1 = r1 - delta;
            int nr2 = r2 - delta;

            if (nr2 < 1)
            {
                if (!clampAll) return null;
                nr1 = 1; nr2 = 1;
            }
            else if (nr1 < 1)
            {
                nr1 = 1;
            }

            string start = ColToLetters(c1) + nr1.ToString();
            if (isSingle) return start;
            return start + ":" + ColToLetters(c2) + nr2.ToString();
        }

        private static string ColToLetters(int col)
        {
            StringBuilder sb = new StringBuilder();
            int n = col;
            while (n > 0)
            {
                int rem = (n - 1) % 26;
                sb.Insert(0, (char)('A' + rem));
                n = (n - 1) / 26;
            }
            return sb.ToString();
        }

        private static XDocument LoadXml(byte[] data)
        {
            using (MemoryStream ms = new MemoryStream(data))
            {
                return XDocument.Load(ms, LoadOptions.PreserveWhitespace);
            }
        }

        private static byte[] SaveXml(XDocument doc)
        {
            XmlWriterSettings settings = new XmlWriterSettings();
            settings.Encoding = new UTF8Encoding(false);
            settings.OmitXmlDeclaration = false;
            settings.Indent = false;
            using (MemoryStream ms = new MemoryStream())
            {
                using (XmlWriter xw = XmlWriter.Create(ms, settings))
                {
                    doc.Save(xw);
                }
                return ms.ToArray();
            }
        }
    }

    // ==================== CLI 入口（与 Python 跨平台 CLI 参数保持一致） ====================
    internal static class CliRunner
    {
        private const int ATTACH_PARENT_PROCESS = -1;

        [DllImport("kernel32.dll")]
        private static extern bool AttachConsole(int dwProcessId);

        public static int Run(string[] args, bool english)
        {
            if (!Console.IsOutputRedirected && !Console.IsErrorRedirected)
            {
                AttachConsole(ATTACH_PARENT_PROCESS);
            }

            List<string> inputs = new List<string>();
            string outPath = "";
            bool overwrite = false;
            bool keepTree = true;
            ConvertOptions opts = new ConvertOptions();
            opts.English = english;

            for (int i = 0; i < args.Length; i++)
            {
                string a = args[i];
                if (a == "-h" || a == "--help" || a == "/?")
                {
                    PrintHelp(english);
                    return 0;
                }
                else if (a == "-i" || a == "--in" || a == "--input")
                {
                    if (i + 1 >= args.Length) { Console.Error.WriteLine(english ? "Missing value for " + a : "缺少参数值：" + a); return 2; }
                    inputs.Add(args[++i]);
                }
                else if (a == "-o" || a == "--out" || a == "--output")
                {
                    if (i + 1 >= args.Length) { Console.Error.WriteLine(english ? "Missing value for " + a : "缺少参数值：" + a); return 2; }
                    outPath = args[++i];
                }
                else if (a == "--overwrite")
                {
                    overwrite = true;
                }
                else if (a == "--flat")
                {
                    keepTree = false;
                }
                else if (a == "--unmerge")
                {
                    opts.UnmergeFill = true;
                }
                else if (a == "--trim-top-empty")
                {
                    opts.TrimTopEmptyRows = true;
                }
                else if (a == "--skip-top-rows")
                {
                    if (i + 1 >= args.Length) { Console.Error.WriteLine(english ? "Missing value for --skip-top-rows" : "缺少参数值：--skip-top-rows"); return 2; }
                    int n;
                    if (!int.TryParse(args[++i], out n) || n < 0)
                    {
                        Console.Error.WriteLine(english ? "Invalid --skip-top-rows value (must be >= 0)" : "--skip-top-rows 必须为 >= 0 的整数");
                        return 2;
                    }
                    opts.SkipTopRows = n;
                }
                else if (a == "--memoq-clean")
                {
                    opts.UnmergeFill = true;
                    opts.TrimTopEmptyRows = true;
                }
                else if (a.StartsWith("-"))
                {
                    Console.Error.WriteLine((english ? "Unknown option: " : "未知参数：") + a);
                    PrintHelp(english);
                    return 2;
                }
                else
                {
                    inputs.Add(a);
                }
            }

            if (inputs.Count == 0 || string.IsNullOrEmpty(outPath))
            {
                Console.Error.WriteLine(english ? "Both --in and --out are required." : "必须指定 --in（输入文件或目录）和 --out（输出文件或目录）。");
                PrintHelp(english);
                return 2;
            }

            // Single-file input + explicit .xlsx/.xlsm output file path
            if (inputs.Count == 1 && File.Exists(inputs[0]) && XlsxFix.IsSupportedOpenXml(outPath))
            {
                string srcFile = Path.GetFullPath(inputs[0]);
                string dstFile = Path.GetFullPath(outPath);
                if (string.Equals(srcFile, dstFile, StringComparison.OrdinalIgnoreCase))
                {
                    Console.WriteLine(english ? "SKIP (same as input): " + srcFile : "跳过（源=输出）：" + srcFile);
                    return 0;
                }
                if (File.Exists(dstFile) && !overwrite)
                {
                    Console.WriteLine(english ? "SKIP (already exists, use --overwrite): " + dstFile : "跳过（已存在，加 --overwrite 可覆盖）：" + dstFile);
                    return 0;
                }
                string msg;
                bool ok = XlsxFix.Convert(srcFile, dstFile, opts, out msg);
                Console.WriteLine((ok ? "OK: " : "FAIL: ") + Path.GetFileName(srcFile) + " — " + msg);
                return ok ? 0 : 1;
            }

            string dstDir = Path.GetFullPath(outPath);
            if (!Directory.Exists(dstDir)) Directory.CreateDirectory(dstDir);

            List<KeyValuePair<string, string>> filePairs = new List<KeyValuePair<string, string>>();
            foreach (string inp in inputs)
            {
                if (File.Exists(inp))
                {
                    string full = Path.GetFullPath(inp);
                    filePairs.Add(new KeyValuePair<string, string>(full, Path.GetFileName(full)));
                }
                else if (Directory.Exists(inp))
                {
                    string rootDir = Path.GetFullPath(inp).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
                    List<string> collected = new List<string>();
                    CollectRecursive(rootDir, collected, dstDir);
                    foreach (string f in collected)
                    {
                        string rel = f.StartsWith(rootDir, StringComparison.OrdinalIgnoreCase)
                            ? f.Substring(rootDir.Length).TrimStart('\\', '/')
                            : Path.GetFileName(f);
                        filePairs.Add(new KeyValuePair<string, string>(f, rel));
                    }
                }
                else
                {
                    Console.Error.WriteLine((english ? "Input not found: " : "输入路径不存在：") + inp);
                    return 1;
                }
            }

            if (filePairs.Count == 0)
            {
                Console.WriteLine(english ? "No Excel files found." : "未找到 Excel 文件。");
                return 0;
            }

            int okCount = 0, failCount = 0, skipCount = 0;
            foreach (KeyValuePair<string, string> kv in filePairs)
            {
                string src = kv.Key;
                string rel = kv.Value;
                string target = keepTree ? Path.Combine(dstDir, rel) : Path.Combine(dstDir, Path.GetFileName(src));

                if (string.Equals(Path.GetFullPath(src), Path.GetFullPath(target), StringComparison.OrdinalIgnoreCase))
                {
                    skipCount++;
                    Console.WriteLine((english ? "SKIP (same as input): " : "跳过（源=输出）：") + rel);
                    continue;
                }
                if (File.Exists(target) && !overwrite)
                {
                    skipCount++;
                    Console.WriteLine((english ? "SKIP (exists): " : "跳过（已存在）：") + rel);
                    continue;
                }

                string msg;
                bool ok = XlsxFix.Convert(src, target, opts, out msg);
                if (ok)
                {
                    okCount++;
                    Console.WriteLine("OK: " + rel + " — " + msg);
                }
                else
                {
                    failCount++;
                    Console.Error.WriteLine("FAIL: " + rel + " — " + msg);
                }
            }

            Console.WriteLine(english
                ? string.Format("Done: {0} OK, {1} failed, {2} skipped", okCount, failCount, skipCount)
                : string.Format("完成：成功 {0}，失败 {1}，跳过 {2}", okCount, failCount, skipCount));
            return failCount > 0 ? 1 : 0;
        }

        private static void CollectRecursive(string dir, List<string> result, string excludeDir)
        {
            if (!string.IsNullOrEmpty(excludeDir))
            {
                string a = Path.GetFullPath(dir).TrimEnd('\\', '/');
                string b = Path.GetFullPath(excludeDir).TrimEnd('\\', '/');
                if (string.Equals(a, b, StringComparison.OrdinalIgnoreCase)) return;
            }
            foreach (string f in Directory.GetFiles(dir))
            {
                if (XlsxFix.IsSupportedOpenXml(f) || XlsxFix.IsLegacyBinaryExcel(f))
                    result.Add(f);
            }
            foreach (string d in Directory.GetDirectories(dir))
            {
                CollectRecursive(d, result, excludeDir);
            }
        }

        private static void PrintHelp(bool en)
        {
            if (en)
            {
                Console.WriteLine("ExcelFastFix - Convert XLSX inlineStr to sharedStrings and clean irregular Excel files for memoQ");
                Console.WriteLine("Usage:");
                Console.WriteLine("  ExcelFastFix_EN.exe --in <file_or_folder> --out <file_or_folder> [options]");
                Console.WriteLine("Options:");
                Console.WriteLine("  -i, --in <path>          Input .xlsx/.xlsm file or folder (repeatable)");
                Console.WriteLine("  -o, --out <path>         Output file (single input) or output folder");
                Console.WriteLine("  --unmerge                Unmerge merged cells and fill all cells with top-left value");
                Console.WriteLine("  --trim-top-empty         Remove leading empty rows so first non-empty row becomes row 1");
                Console.WriteLine("  --skip-top-rows <N>      Remove the top N rows before trimming (default: 0)");
                Console.WriteLine("  --memoq-clean            Shorthand for --unmerge --trim-top-empty");
                Console.WriteLine("  --overwrite              Overwrite existing output files");
                Console.WriteLine("  --flat                   Do not preserve subfolder structure");
                Console.WriteLine("  -h, --help               Show this help");
            }
            else
            {
                Console.WriteLine("ExcelFastFix - 转换 XLSX inlineStr 为 sharedStrings，并支持面向 memoQ 的不规范表格预处理");
                Console.WriteLine("用法：");
                Console.WriteLine("  ExcelFastFix.exe --in <文件或文件夹> --out <文件或文件夹> [选项]");
                Console.WriteLine("选项：");
                Console.WriteLine("  -i, --in <路径>          输入 .xlsx/.xlsm 文件或文件夹（可重复）");
                Console.WriteLine("  -o, --out <路径>         输出文件（单文件输入时）或输出文件夹");
                Console.WriteLine("  --unmerge                取消合并单元格，并将左上角值填充到拆分后的每个格子");
                Console.WriteLine("  --trim-top-empty         删除顶部连续空白行，让第一个非空行成为第 1 行");
                Console.WriteLine("  --skip-top-rows <N>      跳过（删除）顶部前 N 行（默认 0，可与 --trim-top-empty 组合）");
                Console.WriteLine("  --memoq-clean            快捷组合，等价于 --unmerge --trim-top-empty");
                Console.WriteLine("  --overwrite              覆盖已存在的输出文件");
                Console.WriteLine("  --flat                   不保留原有子文件夹结构");
                Console.WriteLine("  -h, --help               显示帮助信息");
            }
        }
    }
}
