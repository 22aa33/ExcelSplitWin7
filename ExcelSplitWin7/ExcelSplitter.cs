using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml;

namespace ExcelSplitWin7
{
    public sealed class SheetContent
    {
        public List<string> Headers { get; set; }
        public List<List<string>> Rows { get; set; }
    }

    internal sealed class WorkbookSheetRef
    {
        public string Name;
        public string RelId;
        public string Path;
    }

    public static class ExcelSplitter
    {
        public static List<string> ListSheets(string sourceXlsx)
        {
            var refs = ReadWorkbookSheetRefs(sourceXlsx);
            return refs.Select(x => x.Name).ToList();
        }

        public static SheetContent ReadSheet(string sourceXlsx, string sheetName)
        {
            var refs = ReadWorkbookSheetRefs(sourceXlsx);
            var target = refs.FirstOrDefault(x => string.Equals(x.Name, sheetName, StringComparison.Ordinal));
            if (target == null)
            {
                throw new InvalidOperationException("找不到工作表: " + sheetName);
            }

            using (var zip = ZipFile.OpenRead(sourceXlsx))
            {
                var sharedStrings = ReadSharedStrings(zip);
                var table = ReadWorksheet(zip, target.Path, sharedStrings);

                if (table.Count == 0)
                {
                    return new SheetContent { Headers = new List<string>(), Rows = new List<List<string>>() };
                }

                var headers = table[0];
                var rows = table.Skip(1).ToList();
                return new SheetContent { Headers = headers, Rows = rows };
            }
        }

        public static List<string> SplitByColumn(string sourceXlsx, string sheetName, int columnIndex, string fieldName)
        {
            var content = ReadSheet(sourceXlsx, sheetName);
            var headers = content.Headers;
            var rows = content.Rows;

            var width = headers.Count;
            foreach (var row in rows)
            {
                if (row.Count > width) width = row.Count;
            }
            width = Math.Max(1, width);

            if (columnIndex < 0 || columnIndex >= width)
            {
                throw new InvalidOperationException("列索引超出范围");
            }

            var normalizedHeaders = new List<string>();
            for (int i = 0; i < width; i++)
            {
                var h = i < headers.Count ? headers[i] : "";
                h = string.IsNullOrWhiteSpace(h) ? "Column" + (i + 1) : h.Trim();
                normalizedHeaders.Add(h);
            }

            var groups = new Dictionary<string, List<List<string>>>(StringComparer.OrdinalIgnoreCase);
            foreach (var raw in rows)
            {
                var row = new List<string>(raw);
                while (row.Count < width) row.Add("");

                var key = row[columnIndex];
                key = string.IsNullOrWhiteSpace(key) ? "EMPTY" : key.Trim();

                if (!groups.ContainsKey(key))
                {
                    groups[key] = new List<List<string>>();
                }
                groups[key].Add(row);
            }

            var dir = Path.GetDirectoryName(sourceXlsx);
            var safeField = SanitizeFileName(string.IsNullOrWhiteSpace(fieldName) ? "Field" : fieldName.Trim());
            var outputs = new List<string>();
            var usedNames = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            foreach (var kv in groups.OrderBy(x => x.Key, StringComparer.OrdinalIgnoreCase))
            {
                var safeValue = SanitizeFileName(kv.Key);
                var baseName = safeField + "_" + safeValue;
                var finalName = baseName;

                var count = usedNames.ContainsKey(baseName) ? usedNames[baseName] : 0;
                if (count > 0)
                {
                    finalName = baseName + "_" + (count + 1);
                }
                usedNames[baseName] = count + 1;

                var targetFile = Path.Combine(dir, finalName + ".xlsx");
                WriteSimpleXlsx(targetFile, sheetName, normalizedHeaders, kv.Value);
                outputs.Add(targetFile);
            }

            return outputs;
        }

        private static List<WorkbookSheetRef> ReadWorkbookSheetRefs(string sourceXlsx)
        {
            using (var zip = ZipFile.OpenRead(sourceXlsx))
            {
                var wbEntry = zip.GetEntry("xl/workbook.xml");
                var relEntry = zip.GetEntry("xl/_rels/workbook.xml.rels");
                if (wbEntry == null || relEntry == null)
                {
                    throw new InvalidOperationException("无效 Excel 文件，缺少 workbook 结构");
                }

                var relMap = new Dictionary<string, string>(StringComparer.Ordinal);
                var relDoc = new XmlDocument();
                using (var stream = relEntry.Open()) relDoc.Load(stream);
                foreach (XmlNode node in relDoc.SelectNodes("//*[local-name()='Relationship']"))
                {
                    var id = node.Attributes["Id"]?.Value;
                    var target = node.Attributes["Target"]?.Value;
                    if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target))
                    {
                        relMap[id] = target;
                    }
                }

                var result = new List<WorkbookSheetRef>();
                var wbDoc = new XmlDocument();
                using (var stream = wbEntry.Open()) wbDoc.Load(stream);
                foreach (XmlNode node in wbDoc.SelectNodes("//*[local-name()='sheet']"))
                {
                    var name = node.Attributes["name"]?.Value;
                    var relId = node.Attributes["r:id"]?.Value ?? node.Attributes["id"]?.Value;
                    if (string.IsNullOrEmpty(name) || string.IsNullOrEmpty(relId) || !relMap.ContainsKey(relId))
                    {
                        continue;
                    }

                    var target = relMap[relId];
                    string normalized;
                    if (target.StartsWith("/", StringComparison.Ordinal))
                    {
                        normalized = target.TrimStart('/');
                    }
                    else if (target.StartsWith("xl/", StringComparison.OrdinalIgnoreCase))
                    {
                        normalized = target;
                    }
                    else
                    {
                        normalized = "xl/" + target;
                    }

                    result.Add(new WorkbookSheetRef { Name = name, RelId = relId, Path = normalized });
                }

                if (result.Count == 0)
                {
                    throw new InvalidOperationException("工作簿没有可读工作表");
                }

                return result;
            }
        }

        private static List<string> ReadSharedStrings(ZipArchive zip)
        {
            var entry = zip.GetEntry("xl/sharedStrings.xml");
            if (entry == null)
            {
                return new List<string>();
            }

            var list = new List<string>();
            var doc = new XmlDocument();
            using (var s = entry.Open()) doc.Load(s);

            foreach (XmlNode si in doc.SelectNodes("//*[local-name()='si']"))
            {
                var sb = new StringBuilder();
                foreach (XmlNode t in si.SelectNodes(".//*[local-name()='t']"))
                {
                    sb.Append(t.InnerText);
                }
                list.Add(sb.ToString());
            }
            return list;
        }

        private static List<List<string>> ReadWorksheet(ZipArchive zip, string worksheetPath, List<string> sharedStrings)
        {
            var entry = zip.GetEntry(worksheetPath.Replace('\\', '/'));
            if (entry == null)
            {
                throw new InvalidOperationException("缺少工作表文件: " + worksheetPath);
            }

            var doc = new XmlDocument();
            using (var stream = entry.Open()) doc.Load(stream);

            var rows = new SortedDictionary<int, SortedDictionary<int, string>>();
            var maxCol = -1;
            var maxRow = -1;

            foreach (XmlNode rowNode in doc.SelectNodes("//*[local-name()='row']"))
            {
                var rowIndexText = rowNode.Attributes["r"]?.Value;
                int rowIndex;
                if (!int.TryParse(rowIndexText, out rowIndex))
                {
                    rowIndex = maxRow + 2;
                }
                rowIndex -= 1;
                maxRow = Math.Max(maxRow, rowIndex);

                if (!rows.ContainsKey(rowIndex))
                {
                    rows[rowIndex] = new SortedDictionary<int, string>();
                }

                var currentCol = 0;
                foreach (XmlNode cell in rowNode.SelectNodes("./*[local-name()='c']"))
                {
                    var refText = cell.Attributes["r"]?.Value;
                    var col = ColumnIndexFromRef(refText);
                    if (col < 0) col = currentCol;
                    currentCol = col + 1;

                    var type = cell.Attributes["t"]?.Value ?? "";
                    var valueNode = cell.SelectSingleNode("./*[local-name()='v']");
                    var inlineNode = cell.SelectSingleNode("./*[local-name()='is']/*[local-name()='t']");

                    var text = "";
                    if (type == "s")
                    {
                        int idx;
                        if (valueNode != null && int.TryParse(valueNode.InnerText, out idx) && idx >= 0 && idx < sharedStrings.Count)
                        {
                            text = sharedStrings[idx];
                        }
                    }
                    else if (type == "inlineStr")
                    {
                        text = inlineNode?.InnerText ?? "";
                    }
                    else if (type == "b")
                    {
                        text = valueNode?.InnerText == "1" ? "TRUE" : "FALSE";
                    }
                    else
                    {
                        text = valueNode?.InnerText ?? "";
                    }

                    rows[rowIndex][col] = text;
                    maxCol = Math.Max(maxCol, col);
                }
            }

            var table = new List<List<string>>();
            if (maxRow < 0 || maxCol < 0)
            {
                return table;
            }

            for (int r = 0; r <= maxRow; r++)
            {
                var line = new List<string>();
                for (int c = 0; c <= maxCol; c++)
                {
                    if (rows.ContainsKey(r) && rows[r].ContainsKey(c))
                    {
                        line.Add(rows[r][c]);
                    }
                    else
                    {
                        line.Add("");
                    }
                }
                table.Add(line);
            }

            return table;
        }

        private static int ColumnIndexFromRef(string cellRef)
        {
            if (string.IsNullOrEmpty(cellRef)) return -1;
            var letters = new string(cellRef.TakeWhile(char.IsLetter).ToArray());
            if (letters.Length == 0) return -1;

            var result = 0;
            foreach (var ch in letters.ToUpperInvariant())
            {
                if (ch < 'A' || ch > 'Z') return -1;
                result = result * 26 + (ch - 'A' + 1);
            }
            return result - 1;
        }

        private static string SanitizeFileName(string raw)
        {
            var invalid = Path.GetInvalidFileNameChars();
            var sb = new StringBuilder();
            foreach (var ch in raw)
            {
                sb.Append(invalid.Contains(ch) ? '_' : ch);
            }
            var result = sb.ToString().Trim();
            if (string.IsNullOrWhiteSpace(result)) result = "EMPTY";
            if (result.Length > 80) result = result.Substring(0, 80);
            return result;
        }

        private static void WriteSimpleXlsx(string outputPath, string sheetName, List<string> headers, List<List<string>> rows)
        {
            if (File.Exists(outputPath))
            {
                File.Delete(outputPath);
            }

            var tempDir = Path.Combine(Path.GetTempPath(), "xlsx-split-write-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            Directory.CreateDirectory(Path.Combine(tempDir, "_rels"));
            Directory.CreateDirectory(Path.Combine(tempDir, "xl"));
            Directory.CreateDirectory(Path.Combine(tempDir, "xl", "_rels"));
            Directory.CreateDirectory(Path.Combine(tempDir, "xl", "worksheets"));

            try
            {
                File.WriteAllText(Path.Combine(tempDir, "[Content_Types].xml"), ContentTypesXml(), Encoding.UTF8);
                File.WriteAllText(Path.Combine(tempDir, "_rels", ".rels"), RootRelsXml(), Encoding.UTF8);
                File.WriteAllText(Path.Combine(tempDir, "xl", "workbook.xml"), WorkbookXml(sheetName), Encoding.UTF8);
                File.WriteAllText(Path.Combine(tempDir, "xl", "_rels", "workbook.xml.rels"), WorkbookRelsXml(), Encoding.UTF8);
                File.WriteAllText(Path.Combine(tempDir, "xl", "styles.xml"), StylesXml(), Encoding.UTF8);

                var allRows = new List<List<string>> { headers };
                allRows.AddRange(rows);
                File.WriteAllText(Path.Combine(tempDir, "xl", "worksheets", "sheet1.xml"), WorksheetXml(allRows), Encoding.UTF8);

                ZipFile.CreateFromDirectory(tempDir, outputPath, CompressionLevel.Optimal, false);
            }
            finally
            {
                try { Directory.Delete(tempDir, true); } catch { }
            }
        }

        private static string XmlEscape(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            return text.Replace("&", "&amp;")
                       .Replace("<", "&lt;")
                       .Replace(">", "&gt;")
                       .Replace("\"", "&quot;")
                       .Replace("'", "&apos;");
        }

        private static string ColRef(int index)
        {
            var n = index + 1;
            var col = "";
            while (n > 0)
            {
                var rem = (n - 1) % 26;
                col = (char)('A' + rem) + col;
                n = (n - 1) / 26;
            }
            return col;
        }

        private static string WorksheetXml(List<List<string>> rows)
        {
            var sb = new StringBuilder();
            sb.AppendLine("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sb.AppendLine("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
            sb.AppendLine("  <sheetData>");

            for (int r = 0; r < rows.Count; r++)
            {
                var rowNum = r + 1;
                sb.AppendLine("    <row r=\"" + rowNum + "\">");
                var row = rows[r];
                for (int c = 0; c < row.Count; c++)
                {
                    var value = row[c] ?? "";
                    if (value.Length == 0) continue;
                    var cellRef = ColRef(c) + rowNum;
                    sb.AppendLine("      <c r=\"" + cellRef + "\" t=\"inlineStr\"><is><t>" + XmlEscape(value) + "</t></is></c>");
                }
                sb.AppendLine("    </row>");
            }

            sb.AppendLine("  </sheetData>");
            sb.AppendLine("</worksheet>");
            return sb.ToString();
        }

        private static string ContentTypesXml()
        {
            return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
                 + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\n"
                 + "  <Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\n"
                 + "  <Default Extension=\"xml\" ContentType=\"application/xml\"/>\n"
                 + "  <Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>\n"
                 + "  <Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>\n"
                 + "  <Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>\n"
                 + "</Types>\n";
        }

        private static string RootRelsXml()
        {
            return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
                 + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n"
                 + "  <Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>\n"
                 + "</Relationships>\n";
        }

        private static string WorkbookXml(string sheetName)
        {
            var name = string.IsNullOrWhiteSpace(sheetName) ? "Sheet1" : XmlEscape(sheetName.Trim());
            return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
                 + "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">\n"
                 + "  <sheets>\n"
                 + "    <sheet name=\"" + name + "\" sheetId=\"1\" r:id=\"rId1\"/>\n"
                 + "  </sheets>\n"
                 + "</workbook>\n";
        }

        private static string WorkbookRelsXml()
        {
            return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
                 + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n"
                 + "  <Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>\n"
                 + "  <Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>\n"
                 + "</Relationships>\n";
        }

        private static string StylesXml()
        {
            return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
                 + "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n"
                 + "  <fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>\n"
                 + "  <fills count=\"1\"><fill><patternFill patternType=\"none\"/></fill></fills>\n"
                 + "  <borders count=\"1\"><border/></borders>\n"
                 + "  <cellStyleXfs count=\"1\"><xf/></cellStyleXfs>\n"
                 + "  <cellXfs count=\"1\"><xf xfId=\"0\"/></cellXfs>\n"
                 + "  <cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>\n"
                 + "</styleSheet>\n";
        }
    }
}
