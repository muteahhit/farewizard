using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;

namespace FareWizard
{
    /// <summary>
    /// Harici kütüphane (EPPlus/ClosedXML/Excel COM) gerektirmeden OpenXML (.xlsx) ve CSV/TSV
    /// çalışma sayfalarını doğrudan okuyan hafif yardımcı sınıf.
    /// </summary>
    public static class SpreadsheetReader
    {
        public static List<KeyValuePair<int, List<string>>> ReadCsvRows(string filePath)
        {
            List<KeyValuePair<int, List<string>>> result = new List<KeyValuePair<int, List<string>>>();
            using (FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (StreamReader sr = new StreamReader(fs, Encoding.UTF8, true))
            {
                int rowNum = 0;
                while (!sr.EndOfStream)
                {
                    rowNum++;
                    string line = sr.ReadLine();
                    if (string.IsNullOrWhiteSpace(line)) continue;
                    char sep = line.Contains(";") ? ';' : (line.Contains("\t") ? '\t' : ',');
                    string[] parts = line.Split(sep);
                    List<string> cells = new List<string>();
                    foreach (string p in parts)
                        cells.Add((p ?? "").Trim().Trim('"'));
                    result.Add(new KeyValuePair<int, List<string>>(rowNum, cells));
                }
            }
            return result;
        }

        public static List<KeyValuePair<int, List<string>>> ReadXlsxRows(string filePath)
        {
            List<KeyValuePair<int, List<string>>> allRows = new List<KeyValuePair<int, List<string>>>();
            using (FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read))
            {
                List<string> sharedStrings = new List<string>();
                ZipArchiveEntry ssEntry = zip.GetEntry("xl/sharedStrings.xml");
                if (ssEntry == null)
                {
                    foreach (ZipArchiveEntry e in zip.Entries)
                    {
                        if (string.Equals(e.FullName, "xl/sharedStrings.xml", StringComparison.OrdinalIgnoreCase))
                        {
                            ssEntry = e;
                            break;
                        }
                    }
                }

                if (ssEntry != null)
                {
                    using (Stream s = ssEntry.Open())
                    {
                        XmlDocument ssDoc = new XmlDocument();
                        ssDoc.Load(s);
                        XmlNamespaceManager ns = new XmlNamespaceManager(ssDoc.NameTable);
                        ns.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main");
                        XmlNodeList siNodes = ssDoc.SelectNodes("//x:si", ns);
                        if (siNodes != null)
                        {
                            foreach (XmlNode si in siNodes)
                            {
                                sharedStrings.Add(si.InnerText ?? "");
                            }
                        }
                    }
                }

                // İlk çalışma sayfasını (sheet1.xml) bul
                ZipArchiveEntry sheetEntry = zip.GetEntry("xl/worksheets/sheet1.xml");
                if (sheetEntry == null)
                {
                    foreach (ZipArchiveEntry e in zip.Entries)
                    {
                        if (e.FullName.StartsWith("xl/worksheets/sheet", StringComparison.OrdinalIgnoreCase) &&
                            e.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                        {
                            sheetEntry = e;
                            break;
                        }
                    }
                }

                if (sheetEntry == null)
                    throw new Exception("Excel (.xlsx) dosyası içinde çalışma sayfası (sheet1.xml) bulunamadı!");

                using (Stream s = sheetEntry.Open())
                {
                    XmlDocument shDoc = new XmlDocument();
                    shDoc.Load(s);
                    XmlNamespaceManager ns = new XmlNamespaceManager(shDoc.NameTable);
                    ns.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main");
                    XmlNodeList rowNodes = shDoc.SelectNodes("//x:sheetData/x:row", ns);
                    if (rowNodes != null)
                    {
                        int fallbackRowIdx = 0;
                        foreach (XmlNode rowNode in rowNodes)
                        {
                            fallbackRowIdx++;
                            int rNum = fallbackRowIdx;
                            XmlAttribute rAttr = rowNode.Attributes != null ? rowNode.Attributes["r"] : null;
                            if (rAttr != null)
                                int.TryParse(rAttr.Value, out rNum);

                            List<string> rowCells = new List<string>();
                            XmlNodeList cellNodes = rowNode.SelectNodes("x:c", ns);
                            if (cellNodes != null)
                            {
                                int nextColIdx = 0;
                                foreach (XmlNode cNode in cellNodes)
                                {
                                    string cellRef = cNode.Attributes != null && cNode.Attributes["r"] != null
                                        ? cNode.Attributes["r"].Value
                                        : "";
                                    int colIdx = !string.IsNullOrEmpty(cellRef) ? ColumnRefToIndex(cellRef) : nextColIdx;
                                    nextColIdx = colIdx + 1;

                                    string cellType = cNode.Attributes != null && cNode.Attributes["t"] != null
                                        ? cNode.Attributes["t"].Value
                                        : "";
                                    string val = "";
                                    if (cellType == "inlineStr")
                                    {
                                        XmlNode isNode = cNode.SelectSingleNode("x:is", ns);
                                        val = isNode != null ? isNode.InnerText : "";
                                    }
                                    else
                                    {
                                        XmlNode vNode = cNode.SelectSingleNode("x:v", ns);
                                        val = vNode != null ? vNode.InnerText : "";
                                        if (cellType == "s" && !string.IsNullOrEmpty(val))
                                        {
                                            int ssIdx;
                                            if (int.TryParse(val, out ssIdx) && ssIdx >= 0 && ssIdx < sharedStrings.Count)
                                                val = sharedStrings[ssIdx];
                                        }
                                    }

                                    while (rowCells.Count <= colIdx)
                                        rowCells.Add("");
                                    rowCells[colIdx] = (val ?? "").Trim();
                                }
                            }
                            allRows.Add(new KeyValuePair<int, List<string>>(rNum, rowCells));
                        }
                    }
                }
            }
            return allRows;
        }

        private static int ColumnRefToIndex(string cellRef)
        {
            int col = 0;
            for (int i = 0; i < cellRef.Length; i++)
            {
                char ch = cellRef[i];
                if (ch >= 'A' && ch <= 'Z')
                    col = col * 26 + (ch - 'A' + 1);
                else if (ch >= 'a' && ch <= 'z')
                    col = col * 26 + (ch - 'a' + 1);
                else
                    break;
            }
            return col > 0 ? col - 1 : 0;
        }
    }
}
