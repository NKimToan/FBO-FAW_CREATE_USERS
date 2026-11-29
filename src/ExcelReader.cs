using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml.Linq;

namespace FBOCreateUser
{
    /// <summary>Dữ liệu đọc từ sheet đầu tiên của file Excel.</summary>
    public class ExcelData
    {
        public string SheetName;
        public List<string> Headers = new List<string>();
        public List<string[]> Rows = new List<string[]>();
    }

    /// <summary>
    /// Đọc file .xlsx trực tiếp (file .xlsx là file zip chứa XML),
    /// không cần cài Office hay thư viện ngoài.
    /// </summary>
    public static class ExcelReader
    {
        public static ExcelData ReadFirstSheet(string path)
        {
            List<ExcelData> all = ReadAllSheets(path);
            return all.Count > 0 ? all[0] : new ExcelData();
        }

        /// <summary>Đọc tất cả các sheet theo thứ tự trong file.</summary>
        public static List<ExcelData> ReadAllSheets(string path)
        {
            List<ExcelData> list = new List<ExcelData>();
            // FileShare.ReadWrite để vẫn đọc được khi file đang mở trong Excel
            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read))
            {
                List<string> shared = ReadSharedStrings(zip);
                foreach (KeyValuePair<string, string> sh in FindSheets(zip))
                {
                    ZipArchiveEntry entry = GetEntry(zip, sh.Value);
                    if (entry == null) continue;
                    list.Add(ParseSheet(entry, sh.Key, shared));
                }
            }
            if (list.Count == 0) throw new Exception("Không tìm thấy sheet dữ liệu trong file Excel.");
            return list;
        }

        private static ExcelData ParseSheet(ZipArchiveEntry entry, string sheetName, List<string> shared)
        {
            XDocument doc;
            using (Stream s = entry.Open()) doc = XDocument.Load(s);

            SortedDictionary<int, Dictionary<int, string>> rows = new SortedDictionary<int, Dictionary<int, string>>();
            int maxCol = -1;
            int lastRow = -1;
            foreach (XElement rowEl in doc.Descendants().Where(e => e.Name.LocalName == "row"))
            {
                XAttribute rAttr = rowEl.Attribute("r");
                int rowIdx = rAttr != null ? int.Parse(rAttr.Value) - 1 : lastRow + 1;
                lastRow = rowIdx;

                Dictionary<int, string> cells = new Dictionary<int, string>();
                int nextCol = 0;
                foreach (XElement c in rowEl.Elements().Where(e => e.Name.LocalName == "c"))
                {
                    XAttribute ra = c.Attribute("r");
                    int col = ra != null ? ColumnIndex(ra.Value) : nextCol;
                    nextCol = col + 1;
                    string val = CellValue(c, shared);
                    if (!string.IsNullOrEmpty(val))
                    {
                        cells[col] = val;
                        if (col > maxCol) maxCol = col;
                    }
                }
                if (cells.Count > 0) rows[rowIdx] = cells;
            }

            ExcelData data = new ExcelData();
            data.SheetName = sheetName;
            if (rows.Count == 0) return data;

            // Dòng có dữ liệu đầu tiên là dòng tiêu đề
            int headerRow = rows.Keys.First();
            Dictionary<int, string> header = rows[headerRow];
            int colCount = maxCol + 1;
            for (int i = 0; i < colCount; i++)
            {
                string h;
                if (!header.TryGetValue(i, out h) || string.IsNullOrWhiteSpace(h))
                    h = "Cột " + ColumnName(i);
                data.Headers.Add(h.Trim());
            }

            foreach (KeyValuePair<int, Dictionary<int, string>> kv in rows)
            {
                if (kv.Key == headerRow) continue;
                string[] arr = new string[colCount];
                for (int i = 0; i < colCount; i++)
                {
                    string v;
                    arr[i] = kv.Value.TryGetValue(i, out v) ? v : "";
                }
                data.Rows.Add(arr);
            }
            return data;
        }

        private static string CellValue(XElement c, List<string> shared)
        {
            XAttribute tAttr = c.Attribute("t");
            string t = tAttr != null ? tAttr.Value : "";

            if (t == "inlineStr")
            {
                XElement isEl = c.Elements().FirstOrDefault(e => e.Name.LocalName == "is");
                return isEl == null ? "" : JoinText(isEl).Trim();
            }

            XElement vEl = c.Elements().FirstOrDefault(e => e.Name.LocalName == "v");
            if (vEl == null) return "";
            string v = vEl.Value;

            if (t == "s")
            {
                int idx;
                if (int.TryParse(v, out idx) && idx >= 0 && idx < shared.Count) return shared[idx].Trim();
                return "";
            }
            if (t == "b") return v == "1" ? "TRUE" : "FALSE";
            return v.Trim();
        }

        private static List<string> ReadSharedStrings(ZipArchive zip)
        {
            List<string> list = new List<string>();
            ZipArchiveEntry entry = GetEntry(zip, "xl/sharedStrings.xml");
            if (entry == null) return list;
            XDocument doc;
            using (Stream s = entry.Open()) doc = XDocument.Load(s);
            foreach (XElement si in doc.Root.Elements().Where(e => e.Name.LocalName == "si"))
                list.Add(JoinText(si));
            return list;
        }

        // Ghép tất cả thẻ <t> (bỏ qua phần phiên âm <rPh>)
        private static string JoinText(XElement el)
        {
            StringBuilder sb = new StringBuilder();
            foreach (XElement t in el.Descendants().Where(e => e.Name.LocalName == "t"))
            {
                bool inPhonetic = t.Ancestors().Any(a => a.Name.LocalName == "rPh");
                if (!inPhonetic) sb.Append(t.Value);
            }
            return sb.ToString();
        }

        // Danh sách (tên sheet, đường dẫn xml) theo thứ tự trong workbook
        private static List<KeyValuePair<string, string>> FindSheets(ZipArchive zip)
        {
            List<KeyValuePair<string, string>> list = new List<KeyValuePair<string, string>>();
            ZipArchiveEntry wbEntry = GetEntry(zip, "xl/workbook.xml");
            ZipArchiveEntry relEntry = GetEntry(zip, "xl/_rels/workbook.xml.rels");
            if (wbEntry == null || relEntry == null)
            {
                list.Add(new KeyValuePair<string, string>("Sheet1", "xl/worksheets/sheet1.xml"));
                return list;
            }

            XDocument wb, rels;
            using (Stream s = wbEntry.Open()) wb = XDocument.Load(s);
            using (Stream s = relEntry.Open()) rels = XDocument.Load(s);

            foreach (XElement sheet in wb.Descendants().Where(e => e.Name.LocalName == "sheet"))
            {
                XAttribute nameAttr = sheet.Attribute("name");
                XAttribute idAttr = sheet.Attributes().FirstOrDefault(a => a.Name.LocalName == "id");
                if (idAttr == null) continue;
                XElement rel = rels.Descendants().FirstOrDefault(e =>
                    e.Name.LocalName == "Relationship" &&
                    e.Attribute("Id") != null && e.Attribute("Id").Value == idAttr.Value);
                if (rel == null || rel.Attribute("Target") == null) continue;

                string target = rel.Attribute("Target").Value.Replace('\\', '/');
                target = target.StartsWith("/") ? target.TrimStart('/') : "xl/" + target;
                list.Add(new KeyValuePair<string, string>(nameAttr != null ? nameAttr.Value : "Sheet", target));
            }
            return list;
        }

        private static ZipArchiveEntry GetEntry(ZipArchive zip, string path)
        {
            return zip.Entries.FirstOrDefault(e =>
                string.Equals(e.FullName.Replace('\\', '/'), path, StringComparison.OrdinalIgnoreCase));
        }

        // "C12" -> 2 (đếm từ 0)
        private static int ColumnIndex(string cellRef)
        {
            int n = 0;
            foreach (char ch in cellRef)
            {
                if (!char.IsLetter(ch)) break;
                n = n * 26 + (char.ToUpperInvariant(ch) - 'A' + 1);
            }
            return n - 1;
        }

        private static string ColumnName(int index)
        {
            string s = "";
            int n = index + 1;
            while (n > 0)
            {
                int m = (n - 1) % 26;
                s = (char)('A' + m) + s;
                n = (n - 1) / 26;
            }
            return s;
        }
    }
}
