using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace FareWizard
{
    /// <summary>
    /// Grup Ücreti Çalışma Sihirbazı için:
    /// 1) Yüklenen Acente Talep Listesi Excel/CSV dosyasının "Base+YR" sütununu otomatik doldurup çıktı verme (Madde 2),
    /// 2) Sefer sefer yapılan detaylı analizleri Microsoft Word (.docx) formatında dışa aktarma (Madde 3),
    /// 3) Sefer sefer yapılan detaylı analizleri PDF (.pdf) formatında dışa aktarma (Madde 3)
    /// işlemlerini yürütür.
    /// </summary>
    public static class FareWizardDocumentExporter
    {
        // =====================================================================
        // 1. TALEP LİSTESİNİ DOLDUR ("Base+YR" SÜTUNUNA ÖNERİLEN ÜCRETLERİ İŞLE)
        // =====================================================================
        public static void FillAgencyRequestExcelWithBaseYr(
            string sourceRequestFilePath,
            string outputFilePath,
            List<FareWizardAnalysisResult> legResults,
            out int updatedRowCount)
        {
            updatedRowCount = 0;
            if (string.IsNullOrWhiteSpace(outputFilePath))
                throw new ArgumentException("Çıktı dosya yolu boş olamaz.");

            List<FareWizardAnalysisResult> safeLegs = legResults ?? new List<FareWizardAnalysisResult>();
            if (safeLegs.Count == 0)
                throw new InvalidOperationException("Doldurulacak analiz sonucu bulunamadı. Lütfen önce analiz çalıştırın.");

            string outDir = Path.GetDirectoryName(outputFilePath);
            if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                Directory.CreateDirectory(outDir);

            // Her Excel satır indeksine (SourceExcelRowIndex) karşılık gelen toplam önerilen Base+YR tutarını hesapla
            // Eğer bir Excel satırında birden fazla segment varsa (örn. 4-segmentli AJET GRUP TALEP LİSTESİ veya CDGESB-ESBCDG),
            // o satırdaki tüm bacakların önerilen Base+YR toplamı (Roundtrip Base+YR) ilgili satırın Base+YR hücresine yazılır.
            Dictionary<int, double> baseYrByExcelRow = new Dictionary<int, double>();
            var byExcelRow = safeLegs
                .Where(x => x != null && x.SourceExcelRowIndex > 0)
                .GroupBy(x => x.SourceExcelRowIndex);

            foreach (var grp in byExcelRow)
            {
                double rowSumBaseYr = Math.Round(grp.Sum(x => x.PrimaryRecommendedBaseYr > 0 ? x.PrimaryRecommendedBaseYr : x.PrimaryRecommendedFare), 2);
                baseYrByExcelRow[grp.Key] = rowSumBaseYr;
            }

            // Ayrıca Talep No (RefNo) ve Parkur bazlı yedek eşleşme sözlüğü hazırla
            Dictionary<string, double> baseYrByRef = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);
            List<RoundtripFareWizardSummary> rtList = GroupFareWizardEngine.BuildRoundtripSummaries(safeLegs);
            foreach (RoundtripFareWizardSummary rt in rtList)
            {
                if (!string.IsNullOrWhiteSpace(rt.RefNo) && !baseYrByRef.ContainsKey(rt.RefNo))
                {
                    baseYrByRef[rt.RefNo] = rt.RoundtripRecommendedBaseYr;
                }
            }

            bool hasValidSourceFile = !string.IsNullOrWhiteSpace(sourceRequestFilePath) && File.Exists(sourceRequestFilePath);
            if (hasValidSourceFile)
            {
                string srcExt = (Path.GetExtension(sourceRequestFilePath) ?? "").ToLowerInvariant();
                string outExt = (Path.GetExtension(outputFilePath) ?? "").ToLowerInvariant();

                if (srcExt == ".xlsx" && outExt == ".xlsx")
                {
                    if (TryFillExistingXlsxInPlace(sourceRequestFilePath, outputFilePath, baseYrByExcelRow, baseYrByRef, safeLegs, out updatedRowCount))
                    {
                        return;
                    }
                }
                else if ((srcExt == ".csv" || srcExt == ".txt" || srcExt == ".tsv") && (outExt == ".csv" || outExt == ".txt" || outExt == ".tsv"))
                {
                    if (TryFillExistingCsvInPlace(sourceRequestFilePath, outputFilePath, baseYrByExcelRow, baseYrByRef, safeLegs, out updatedRowCount))
                    {
                        return;
                    }
                }
            }

            // Kaynak dosya yoksa (panodan yapıştırıldıysa) veya farklı formata kaydediliyorsa:
            // AJET GRUP TALEP LİSTESİ formatında Base+YR sütunu doldurulmuş yeni Excel (.xlsx) oluştur
            WriteFilledRequestsWorkbookXlsx(outputFilePath, rtList, safeLegs, out updatedRowCount);
        }

        private static bool TryFillExistingXlsxInPlace(
            string sourceXlsxPath,
            string outputXlsxPath,
            Dictionary<int, double> baseYrByExcelRow,
            Dictionary<string, double> baseYrByRef,
            List<FareWizardAnalysisResult> legResults,
            out int updatedCount)
        {
            updatedCount = 0;
            try
            {
                if (!string.Equals(Path.GetFullPath(sourceXlsxPath), Path.GetFullPath(outputXlsxPath), StringComparison.OrdinalIgnoreCase))
                {
                    File.Copy(sourceXlsxPath, outputXlsxPath, true);
                }

                using (FileStream fs = new FileStream(outputXlsxPath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Update))
                {
                    // 1. sharedStrings.xml oku
                    List<string> sharedStrings = new List<string>();
                    ZipArchiveEntry ssEntry = zip.Entries.FirstOrDefault(e => string.Equals(e.FullName, "xl/sharedStrings.xml", StringComparison.OrdinalIgnoreCase));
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
                                    sharedStrings.Add(si.InnerText ?? "");
                            }
                        }
                    }

                    List<ZipArchiveEntry> sheetEntries = zip.Entries
                        .Where(e => e.FullName.StartsWith("xl/worksheets/sheet", StringComparison.OrdinalIgnoreCase) &&
                                    e.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                        .OrderBy(e => e.FullName, StringComparer.OrdinalIgnoreCase)
                        .ToList();

                    int globalRowCounter = 0;
                    int seqDataRowMatch = 0;

                    foreach (ZipArchiveEntry sheetEntry in sheetEntries)
                    {
                        XmlDocument shDoc = new XmlDocument();
                        shDoc.PreserveWhitespace = true;
                        using (Stream s = sheetEntry.Open())
                        {
                            shDoc.Load(s);
                        }

                        string nsUri = shDoc.DocumentElement != null && !string.IsNullOrEmpty(shDoc.DocumentElement.NamespaceURI)
                            ? shDoc.DocumentElement.NamespaceURI
                            : "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                        XmlNamespaceManager ns = new XmlNamespaceManager(shDoc.NameTable);
                        ns.AddNamespace("x", nsUri);

                        XmlNodeList rowNodes = shDoc.SelectNodes("//x:sheetData/x:row", ns);
                        if (rowNodes == null || rowNodes.Count == 0)
                            continue;

                        int headerRowGlobalIdx = -1;
                        int colBaseYr = -1;
                        int colRefNo = -1;
                        int maxHeaderColIdx = -1;
                        XmlNode headerRowNode = null;

                        // İlk 50 satırda başlık satırını ve "Base+YR" sütununu ara
                        int scanCount = 0;
                        foreach (XmlNode rNode in rowNodes)
                        {
                            scanCount++;
                            if (scanCount > 50) break;

                            Dictionary<int, string> rowMap = ExtractRowCellValues(rNode, ns, sharedStrings);
                            int cBase = -1;
                            int cRef = -1;
                            bool hasRouteOrAgencyHeader = false;
                            int maxCol = -1;

                            foreach (KeyValuePair<int, string> kv in rowMap)
                            {
                                if (kv.Key > maxCol) maxCol = kv.Key;
                                string raw = (kv.Value ?? "").Trim();
                                if (string.IsNullOrEmpty(raw)) continue;
                                string u = raw.ToUpperInvariant().Replace("_", " ").Replace("-", " ");

                                if (raw.IndexOf("Base+YR", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                    u.Contains("BASE+YR") || u.Contains("BASE YR"))
                                {
                                    cBase = kv.Key;
                                }
                                else if (cBase < 0 && (u == "UCRET" || u == "TEKLIF" || u == "ONERILEN UCRET"))
                                {
                                    cBase = kv.Key;
                                }

                                if (u.Contains("TALEP NO") || u.Contains("REF NO") || u == "REQUESTNO" || u == "REF")
                                {
                                    cRef = kv.Key;
                                }

                                if (u.Contains("DEP 1") || u.Contains("PARKUR") || u.Contains("MARKET") ||
                                    u.Contains("SEMIROUTE") || u.Contains("AGT NAME") || u.Contains("ACENTE") || u == "PAX")
                                {
                                    hasRouteOrAgencyHeader = true;
                                }
                            }

                            if (cBase >= 0 || hasRouteOrAgencyHeader)
                            {
                                headerRowGlobalIdx = globalRowCounter + scanCount;
                                colBaseYr = cBase;
                                colRefNo = cRef;
                                maxHeaderColIdx = maxCol;
                                headerRowNode = rNode;
                                break;
                            }
                        }

                        // Eğer başlık satırı bulundu ama "Base+YR" sütunu yoksa sona "Base+YR" başlığı ekle
                        if (headerRowNode != null && colBaseYr < 0)
                        {
                            colBaseYr = Math.Max(0, maxHeaderColIdx + 1);
                            int hRowAttr = GetRowNumberAttr(headerRowNode, 1);
                            SetRowInlineStringCell(shDoc, headerRowNode, ns, nsUri, hRowAttr, colBaseYr, "Base+YR");
                        }

                        bool sheetModified = false;
                        int localIdx = 0;
                        foreach (XmlNode rNode in rowNodes)
                        {
                            localIdx++;
                            globalRowCounter++;

                            if (headerRowGlobalIdx > 0 && globalRowCounter <= headerRowGlobalIdx)
                                continue;

                            Dictionary<int, string> rowMap = ExtractRowCellValues(rNode, ns, sharedStrings);
                            if (rowMap.Count == 0)
                                continue;

                            double valToWrite = 0.0;
                            bool matched = false;

                            if (baseYrByExcelRow.TryGetValue(globalRowCounter, out valToWrite) && valToWrite > 0)
                            {
                                matched = true;
                            }
                            else if (colRefNo >= 0 && rowMap.ContainsKey(colRefNo))
                            {
                                string refVal = (rowMap[colRefNo] ?? "").Trim();
                                if (!string.IsNullOrEmpty(refVal) && baseYrByRef.TryGetValue(refVal, out valToWrite) && valToWrite > 0)
                                {
                                    matched = true;
                                }
                            }

                            if (!matched)
                            {
                                // Hücrelerde geçerli bir parkur varsa sıradaki analiz sonucuyla eşleştir
                                bool rowHasAirport = rowMap.Values.Any(v => !string.IsNullOrWhiteSpace(v) && Regex.IsMatch(v.Trim().ToUpperInvariant(), @"^[A-Z]{3}([-/][A-Z]{3})?$"));
                                if (rowHasAirport && seqDataRowMatch < legResults.Count)
                                {
                                    valToWrite = legResults[seqDataRowMatch].PrimaryRecommendedBaseYr;
                                    seqDataRowMatch++;
                                    matched = valToWrite > 0;
                                }
                            }

                            if (matched && colBaseYr >= 0)
                            {
                                int xmlRowNum = GetRowNumberAttr(rNode, localIdx);
                                SetRowNumericCell(shDoc, rNode, ns, nsUri, xmlRowNum, colBaseYr, valToWrite);
                                updatedCount++;
                                sheetModified = true;
                            }
                        }

                        if (sheetModified)
                        {
                            using (Stream sOut = sheetEntry.Open())
                            {
                                sOut.SetLength(0);
                                shDoc.Save(sOut);
                            }
                        }
                    }
                }

                return updatedCount > 0;
            }
            catch
            {
                return false;
            }
        }

        private static bool TryFillExistingCsvInPlace(
            string sourceCsvPath,
            string outputCsvPath,
            Dictionary<int, double> baseYrByExcelRow,
            Dictionary<string, double> baseYrByRef,
            List<FareWizardAnalysisResult> legResults,
            out int updatedCount)
        {
            updatedCount = 0;
            try
            {
                string[] lines = File.ReadAllLines(sourceCsvPath, Encoding.UTF8);
                if (lines == null || lines.Length == 0)
                    return false;

                char sep = ';';
                if (lines[0].Contains("\t")) sep = '\t';
                else if (lines[0].Contains(";")) sep = ';';
                else if (lines[0].Contains(",")) sep = ',';

                List<string> outLines = new List<string>();
                string[] headerParts = lines[0].Split(sep);
                int colBaseYr = -1;
                int colRef = -1;

                for (int c = 0; c < headerParts.Length; c++)
                {
                    string h = (headerParts[c] ?? "").Trim();
                    string u = h.ToUpperInvariant().Replace("_", " ");
                    if (h.IndexOf("Base+YR", StringComparison.OrdinalIgnoreCase) >= 0 || u.Contains("BASE+YR") || u.Contains("BASE YR"))
                        colBaseYr = c;
                    if (u.Contains("TALEP NO") || u.Contains("REF NO") || u == "REF")
                        colRef = c;
                }

                if (colBaseYr < 0)
                {
                    colBaseYr = headerParts.Length;
                    outLines.Add(lines[0] + sep + "Base+YR");
                }
                else
                {
                    outLines.Add(lines[0]);
                }

                for (int i = 1; i < lines.Length; i++)
                {
                    string line = lines[i];
                    if (string.IsNullOrWhiteSpace(line))
                    {
                        outLines.Add(line);
                        continue;
                    }

                    int rowNum = i + 1;
                    List<string> parts = new List<string>(line.Split(sep));
                    while (parts.Count <= colBaseYr)
                        parts.Add("");

                    double val = 0.0;
                    bool matched = false;
                    if (baseYrByExcelRow.TryGetValue(rowNum, out val) && val > 0)
                    {
                        matched = true;
                    }
                    else if (colRef >= 0 && colRef < parts.Count)
                    {
                        string rStr = (parts[colRef] ?? "").Trim();
                        if (!string.IsNullOrEmpty(rStr) && baseYrByRef.TryGetValue(rStr, out val) && val > 0)
                            matched = true;
                    }

                    if (!matched && (i - 1) < legResults.Count)
                    {
                        val = legResults[i - 1].PrimaryRecommendedBaseYr;
                        matched = val > 0;
                    }

                    if (matched)
                    {
                        parts[colBaseYr] = val.ToString("0.##", CultureInfo.InvariantCulture);
                        updatedCount++;
                    }

                    outLines.Add(string.Join(sep.ToString(), parts.ToArray()));
                }

                File.WriteAllLines(outputCsvPath, outLines.ToArray(), new UTF8Encoding(true));
                return updatedCount > 0;
            }
            catch
            {
                return false;
            }
        }

        private static void WriteFilledRequestsWorkbookXlsx(
            string outputFilePath,
            List<RoundtripFareWizardSummary> rtSummaries,
            List<FareWizardAnalysisResult> legResults,
            out int updatedCount)
        {
            updatedCount = 0;
            if (File.Exists(outputFilePath))
                File.Delete(outputFilePath);

            using (FileStream fs = new FileStream(outputFilePath, FileMode.Create, FileAccess.Write, FileShare.None))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                WriteZipEntry(zip, "[Content_Types].xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">
  <Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>
  <Default Extension=""xml"" ContentType=""application/xml""/>
  <Override PartName=""/xl/workbook.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml""/>
  <Override PartName=""/xl/worksheets/sheet1.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>
</Types>");

                WriteZipEntry(zip, "_rels/.rels", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"" Target=""xl/workbook.xml""/>
</Relationships>");

                WriteZipEntry(zip, "xl/workbook.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<workbook xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"" xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">
  <sheets>
    <sheet name=""Doldurulmus_Talep_Listesi"" sheetId=""1"" r:id=""rId1""/>
  </sheets>
</workbook>");

                WriteZipEntry(zip, "xl/_rels/workbook.xml.rels", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet1.xml""/>
</Relationships>");

                StringBuilder sb = new StringBuilder();
                sb.Append(@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main""><sheetData>");

                string[] headers = new string[]
                {
                    "No", "Talep No.", "AGT NAME", "Roundtrip / Parkur", "DEP_DATE_1", "DEP_1", "ARR_1",
                    "DEP_DATE_2", "DEP_3", "ARR_3", "PAX", "Base+YR", "Vergi (USD)", "Vergi Dahil Toplam", "Peak Durumu"
                };

                sb.Append(@"<row r=""1"">");
                for (int c = 0; c < headers.Length; c++)
                {
                    string cRef = ColIndexToLetters(c) + "1";
                    sb.AppendFormat(@"<c r=""{0}"" t=""inlineStr""><is><t>{1}</t></is></c>", cRef, EscapeXml(headers[c]));
                }
                sb.Append("</row>");

                int rIdx = 1;
                foreach (RoundtripFareWizardSummary rt in rtSummaries)
                {
                    rIdx++;
                    updatedCount++;
                    string o1, d1, o2, d2;
                    GroupFareWizardEngine.SplitSemiRoute(rt.OutboundRoute, out o1, out d1);
                    GroupFareWizardEngine.SplitSemiRoute(rt.InboundRoute, out o2, out d2);

                    sb.AppendFormat(CultureInfo.InvariantCulture, @"<row r=""{0}"">", rIdx);
                    AppendXlsxNum(sb, rIdx, 0, rt.JourneyNo);
                    AppendXlsxStr(sb, rIdx, 1, rt.RefNo);
                    AppendXlsxStr(sb, rIdx, 2, rt.AgencyName);
                    AppendXlsxStr(sb, rIdx, 3, rt.RoundtripRouteCode);
                    AppendXlsxStr(sb, rIdx, 4, rt.OutboundDateText);
                    AppendXlsxStr(sb, rIdx, 5, o1);
                    AppendXlsxStr(sb, rIdx, 6, d1);
                    AppendXlsxStr(sb, rIdx, 7, rt.InboundDateText);
                    AppendXlsxStr(sb, rIdx, 8, o2);
                    AppendXlsxStr(sb, rIdx, 9, d2);
                    AppendXlsxNum(sb, rIdx, 10, rt.PaxCount);
                    AppendXlsxNum(sb, rIdx, 11, rt.RoundtripRecommendedBaseYr);
                    AppendXlsxNum(sb, rIdx, 12, rt.TotalTaxUsd);
                    AppendXlsxNum(sb, rIdx, 13, rt.RoundtripRecommendedTotalWithTax);
                    AppendXlsxStr(sb, rIdx, 14, rt.PeakSummary);
                    sb.Append("</row>");
                }

                sb.Append("</sheetData></worksheet>");
                WriteZipEntry(zip, "xl/worksheets/sheet1.xml", sb.ToString());
            }
        }

        private static Dictionary<int, string> ExtractRowCellValues(XmlNode rowNode, XmlNamespaceManager ns, List<string> sharedStrings)
        {
            Dictionary<int, string> map = new Dictionary<int, string>();
            XmlNodeList cells = rowNode.SelectNodes("x:c", ns);
            if (cells == null) return map;

            int nextCol = 0;
            foreach (XmlNode cNode in cells)
            {
                string cellRef = cNode.Attributes != null && cNode.Attributes["r"] != null ? cNode.Attributes["r"].Value : "";
                int colIdx = !string.IsNullOrEmpty(cellRef) ? LettersToColIndex(cellRef) : nextCol;
                nextCol = colIdx + 1;

                string tAttr = cNode.Attributes != null && cNode.Attributes["t"] != null ? cNode.Attributes["t"].Value : "";
                string val = "";
                if (tAttr == "inlineStr")
                {
                    XmlNode isNode = cNode.SelectSingleNode("x:is", ns);
                    val = isNode != null ? isNode.InnerText : "";
                }
                else
                {
                    XmlNode vNode = cNode.SelectSingleNode("x:v", ns);
                    val = vNode != null ? vNode.InnerText : "";
                    if (tAttr == "s" && !string.IsNullOrEmpty(val))
                    {
                        int ssIdx;
                        if (int.TryParse(val, out ssIdx) && ssIdx >= 0 && ssIdx < sharedStrings.Count)
                            val = sharedStrings[ssIdx];
                    }
                }
                map[colIdx] = val ?? "";
            }
            return map;
        }

        private static int GetRowNumberAttr(XmlNode rowNode, int fallback)
        {
            if (rowNode.Attributes != null && rowNode.Attributes["r"] != null)
            {
                int r;
                if (int.TryParse(rowNode.Attributes["r"].Value, out r) && r > 0)
                    return r;
            }
            return fallback;
        }

        private static void SetRowNumericCell(XmlDocument doc, XmlNode rowNode, XmlNamespaceManager ns, string nsUri, int rowNum, int targetColIdx, double numericVal)
        {
            string cellRef = ColIndexToLetters(targetColIdx) + rowNum.ToString(CultureInfo.InvariantCulture);
            XmlNode targetCell = FindOrCreateCellInRow(doc, rowNode, ns, nsUri, targetColIdx, cellRef);

            if (targetCell.Attributes["t"] != null)
                targetCell.Attributes.Remove(targetCell.Attributes["t"]);

            targetCell.RemoveAll();
            XmlAttribute rAttr = doc.CreateAttribute("r");
            rAttr.Value = cellRef;
            targetCell.Attributes.Append(rAttr);

            XmlElement vElem = doc.CreateElement("v", nsUri);
            vElem.InnerText = numericVal.ToString("0.##", CultureInfo.InvariantCulture);
            targetCell.AppendChild(vElem);
        }

        private static void SetRowInlineStringCell(XmlDocument doc, XmlNode rowNode, XmlNamespaceManager ns, string nsUri, int rowNum, int targetColIdx, string textVal)
        {
            string cellRef = ColIndexToLetters(targetColIdx) + rowNum.ToString(CultureInfo.InvariantCulture);
            XmlNode targetCell = FindOrCreateCellInRow(doc, rowNode, ns, nsUri, targetColIdx, cellRef);

            targetCell.RemoveAll();
            XmlAttribute rAttr = doc.CreateAttribute("r");
            rAttr.Value = cellRef;
            targetCell.Attributes.Append(rAttr);

            XmlAttribute tAttr = doc.CreateAttribute("t");
            tAttr.Value = "inlineStr";
            targetCell.Attributes.Append(tAttr);

            XmlElement isElem = doc.CreateElement("is", nsUri);
            XmlElement tElem = doc.CreateElement("t", nsUri);
            tElem.InnerText = textVal ?? "";
            isElem.AppendChild(tElem);
            targetCell.AppendChild(isElem);
        }

        private static XmlNode FindOrCreateCellInRow(XmlDocument doc, XmlNode rowNode, XmlNamespaceManager ns, string nsUri, int targetColIdx, string cellRef)
        {
            XmlNodeList cells = rowNode.SelectNodes("x:c", ns);
            XmlNode insertBeforeNode = null;
            if (cells != null)
            {
                foreach (XmlNode c in cells)
                {
                    string r = c.Attributes != null && c.Attributes["r"] != null ? c.Attributes["r"].Value : "";
                    if (string.Equals(r, cellRef, StringComparison.OrdinalIgnoreCase))
                        return c;

                    int cIdx = LettersToColIndex(r);
                    if (cIdx > targetColIdx && insertBeforeNode == null)
                        insertBeforeNode = c;
                }
            }

            XmlElement newCell = doc.CreateElement("c", nsUri);
            XmlAttribute rAttr = doc.CreateAttribute("r");
            rAttr.Value = cellRef;
            newCell.Attributes.Append(rAttr);

            if (insertBeforeNode != null)
                rowNode.InsertBefore(newCell, insertBeforeNode);
            else
                rowNode.AppendChild(newCell);

            return newCell;
        }

        // =====================================================================
        // 2. SEFER SEFER ANALİZLERİ MICROSOFT WORD (.DOCX) FORMATINDA İNDİRME (MADDE 3)
        // =====================================================================
        public static void ExportAnalysisToWordDocx(
            string filePath,
            List<FareWizardAnalysisResult> legResults,
            List<RoundtripFareWizardSummary> rtSummaries = null)
        {
            if (string.IsNullOrWhiteSpace(filePath))
                throw new ArgumentException("Geçerli bir Word (.docx) dosya yolu belirtilmedi.");

            List<FareWizardAnalysisResult> safeLegs = legResults ?? new List<FareWizardAnalysisResult>();
            List<RoundtripFareWizardSummary> safeRt = rtSummaries ?? GroupFareWizardEngine.BuildRoundtripSummaries(safeLegs);

            string dir = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                Directory.CreateDirectory(dir);

            if (File.Exists(filePath))
                File.Delete(filePath);

            using (FileStream fs = new FileStream(filePath, FileMode.Create, FileAccess.Write, FileShare.None))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                WriteZipEntry(zip, "[Content_Types].xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">
  <Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>
  <Default Extension=""xml"" ContentType=""application/xml""/>
  <Override PartName=""/word/document.xml"" ContentType=""application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml""/>
  <Override PartName=""/word/styles.xml"" ContentType=""application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml""/>
</Types>");

                WriteZipEntry(zip, "_rels/.rels", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"" Target=""word/document.xml""/>
</Relationships>");

                WriteZipEntry(zip, "word/_rels/document.xml.rels", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"" Target=""styles.xml""/>
</Relationships>");

                WriteZipEntry(zip, "word/styles.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<w:styles xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii=""Segoe UI"" w:hAnsi=""Segoe UI"" w:cs=""Segoe UI""/>
        <w:sz w:val=""20""/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
</w:styles>");

                WriteZipEntry(zip, "word/document.xml", BuildWordDocumentXml(safeLegs, safeRt));
            }
        }

        private static string BuildWordDocumentXml(List<FareWizardAnalysisResult> legs, List<RoundtripFareWizardSummary> rtSummaries)
        {
            StringBuilder sb = new StringBuilder();
            sb.Append(@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<w:document xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
  <w:body>");

            // Sayfa Başı Bookmark (Önerilen Ücretler Özetine Dönüş Noktası)
            sb.Append(@"<w:bookmarkStart w:id=""0"" w:name=""top_summary""/><w:bookmarkEnd w:id=""0""/>");

            // Ana Başlık
            AppendWordParagraph(sb, "AJET GRUP ÜCRETİ ÇALIŞMA SİHİRBAZI", true, "002554", 32, "D9E8FB");
            AppendWordParagraph(sb, string.Format(CultureInfo.InvariantCulture,
                "Sefer Bazlı Detaylı Yield Management, Aylık & Günlük Analiz, Mil Prorasyonu, Vergi (Base+YR) ve Roundtrip Raporu  |  Tarih: {0:dd.MM.yyyy HH:mm}  |  Toplam Sefer: {1}  |  Roundtrip Grup: {2}",
                DateTime.Now, legs.Count, rtSummaries.Count), false, "233C5B", 19, null);
            AppendWordParagraph(sb, "💡 İPUCU: Özet tablodaki Parkur kodlarının üzerine tıklayarak doğrudan ilgili parkurun analiz sayfasına atlayabilir, analiz sayfalarındaki '⬆ Önerilen Ücretler Özetine Dön' bağlantısıyla tekrar sayfa başına dönebilirsiniz.", true, "003B7A", 18, "EBF3FC");

            // Bölüm 1: Roundtrip Özet Tablosu (Parkur Hücresi Tıklanabilir İç Bağlantılı)
            if (rtSummaries.Count > 0)
            {
                AppendWordParagraph(sb, "1. ROUNDTRIP (GİDİŞ-DÖNÜŞ) VE YOLCULUK BAZLI ÖNERİLEN ÜCRETLER ÖZETİ (PARKUR ÜZERİNE TIKLA ➔ ANALİZE GİT)", true, "FFFFFF", 22, "003B7A");
                sb.Append(@"<w:tbl><w:tblPr><w:tblW w:w=""5000"" w:type=""pct""/><w:tblBorders>
                  <w:top w:val=""single"" w:sz=""6"" w:space=""0"" w:color=""B8CCE4""/>
                  <w:left w:val=""single"" w:sz=""6"" w:space=""0"" w:color=""B8CCE4""/>
                  <w:bottom w:val=""single"" w:sz=""6"" w:space=""0"" w:color=""B8CCE4""/>
                  <w:right w:val=""single"" w:sz=""6"" w:space=""0"" w:color=""B8CCE4""/>
                  <w:insideH w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""D4E1F2""/>
                  <w:insideV w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""D4E1F2""/>
                </w:tblBorders></w:tblPr>");

                AppendWordTableRow(sb, new string[]
                {
                    "Talep No", "Acente", "Roundtrip / Parkur (Tıkla ➔ Analiz)", "Gidiş / Dönüş Tarihleri", "PAX",
                    "Gidiş (LOW / HIGH)", "Dönüş (LOW / HIGH)", "ÖNERİLEN Base+YR (LOW / HIGH)", "Vergi ($)", "VERGİ DAHİL (LOW / HIGH)"
                }, true, "002554", "FFFFFF");

                foreach (RoundtripFareWizardSummary rt in rtSummaries)
                {
                    string dates = rt.InboundDateText != "-" ? (rt.OutboundDateText + " ➔ " + rt.InboundDateText) : rt.OutboundDateText;
                    int targetRowNum = (rt.LegResults != null && rt.LegResults.Count > 0) ? rt.LegResults[0].RowNumber : rt.JourneyNo;
                    string anchorName = "leg_" + targetRowNum.ToString(CultureInfo.InvariantCulture);
                    AppendWordTableRowWithRouteLink(sb, new string[]
                    {
                        rt.RefNo,
                        rt.AgencyName,
                        "🔗 " + rt.RoundtripRouteCode + (rt.HasPeakLeg ? " (PEAK)" : "") + " ⤵",
                        dates,
                        rt.PaxCount.ToString(CultureInfo.InvariantCulture),
                        string.Format(CultureInfo.InvariantCulture, "L:{0:0} / H:{1:0} {2}", rt.OutboundLowBaseYr, rt.OutboundHighBaseYr, rt.Currency),
                        rt.InboundRoute != "-" ? string.Format(CultureInfo.InvariantCulture, "L:{0:0} / H:{1:0} {2}", rt.InboundLowBaseYr, rt.InboundHighBaseYr, rt.Currency) : "-",
                        string.Format(CultureInfo.InvariantCulture, "LOW: {0:0} | HIGH: {1:0} {2}", rt.RoundtripLowBaseYr, rt.RoundtripHighBaseYr, rt.Currency),
                        string.Format(CultureInfo.InvariantCulture, "{0:0} USD", rt.TotalTaxUsd),
                        string.Format(CultureInfo.InvariantCulture, "LOW: {0:0} | HIGH: {1:0} {2}", rt.RoundtripLowTotalWithTax, rt.RoundtripHighTotalWithTax, rt.Currency)
                    }, 2, anchorName, rt.HasPeakLeg ? "FFF3CD" : "F4F8FC", "002554");
                }
                sb.Append("</w:tbl>");
            }

            // Bölüm 2: Bacak Bazlı Analizler (En Başta: Seferlerden Bağımsız Parkur & Ay Bazlı Tekil Aylık Analiz Tablosu ve Anlatımı)
            AppendWordParagraph(sb, "2. BACAK BAZLI DETAYLI YIELD MANAGEMENT ANALİZLERİ", true, "FFFFFF", 22, "003B7A");

            List<UniqueRouteMonthSummary> uniqueRouteMonths = GroupFareWizardEngine.BuildUniqueRouteMonthSummaries(legs);
            if (uniqueRouteMonths.Count > 0)
            {
                AppendWordParagraph(sb, "2.A — BACAK BAZLI AYLIK ANALİZ (TALEPLERDEKİ PARKUR VE AYLAR BAZINDA SEFERLERDEN BAĞIMSIZ TEKİL TABLO — GEÇMİŞ DÖNEM & İLERİ TARİHLİ AYLIK VERİLER)", true, "002554", 20, "D9E8FB");
                sb.Append(@"<w:tbl><w:tblPr><w:tblW w:w=""5000"" w:type=""pct""/><w:tblBorders>
                  <w:top w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""B8CCE4""/>
                  <w:left w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""B8CCE4""/>
                  <w:bottom w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""B8CCE4""/>
                  <w:right w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""B8CCE4""/>
                  <w:insideH w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""D4E1F2""/>
                  <w:insideV w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""D4E1F2""/>
                </w:tblBorders></w:tblPr>");

                AppendWordTableRow(sb, new string[]
                {
                    "Parkur", "Talep Edilen Ay",
                    "Geçmiş Dönem Aylık (Ay • Sefer • CAP/CYCLE)",
                    "Geçmiş Aylık Ort. LF% & Dolu/Boş Koltuk",
                    "Geçmiş Aylık Birim Gelir & Havuz Base+YR",
                    "İleri Tarihli Aylık (Ay • Konma • Kap/Konma)",
                    "İleri Aylık Güncel LF% & Satılan/Boş Koltuk",
                    "İleri Aylık Güncel Birim Gelir (Min-Max)"
                }, true, "1E4E79", "FFFFFF");

                foreach (UniqueRouteMonthSummary m in uniqueRouteMonths)
                {
                    string pYmInfo = m.HasPastMonthlyMatch
                        ? string.Format(CultureInfo.InvariantCulture, "{0} ({1} sefer • {2} Koltuk)", m.PastMatchedMonthDisplay, m.PastTotalCycle, m.PastRealCapacity)
                        : "Geçmiş aylık veri yok";
                    string pLfInfo = m.HasPastMonthlyMatch
                        ? string.Format(CultureInfo.InvariantCulture, "Ort: %{0:0} (%{1:0}-% {2:0}) | {3} Dolu / {4} Boş", m.PastAvgLfPct, m.PastMinLfPct, m.PastMaxLfPct, m.PastSoldSeats, m.PastIdleSeats)
                        : "-";
                    string pRevInfo = m.HasPastMonthlyMatch
                        ? string.Format(CultureInfo.InvariantCulture, "{0:0} {1} ({2:0}-{3:0}){4}",
                            m.PastAvgUnitRev, m.Currency, m.PastMinUnitRev, m.PastMaxUnitRev,
                            m.PastGivenCount > 0 ? string.Format(CultureInfo.InvariantCulture, " | Havuz({0}): {1:0} Base+YR", m.PastGivenCount, m.PastGivenAvgBaseYr) : "")
                        : "-";

                    string fwYmInfo = m.HasForwardMonthlyMatch
                        ? string.Format(CultureInfo.InvariantCulture, "{0} ({1} konma • {2} Koltuk)", m.ForwardMatchedMonthDisplay, m.ForwardTotalCycle, m.ForwardRealCapacity)
                        : "İleri aylık veri yok";
                    string fwLfInfo = m.HasForwardMonthlyMatch
                        ? string.Format(CultureInfo.InvariantCulture, "Ort: %{0:0} (%{1:0}-% {2:0}) | {3} Satılan / {4} Boş", m.ForwardAvgLfPct, m.ForwardMinLfPct, m.ForwardMaxLfPct, m.ForwardSoldSeats, m.ForwardRemainingSeats)
                        : "-";
                    string fwRevInfo = m.HasForwardMonthlyMatch
                        ? string.Format(CultureInfo.InvariantCulture, "{0:0} {1} ({2:0}-{3:0})", m.ForwardAvgUnitRev, m.Currency, m.ForwardMinUnitRev, m.ForwardMaxUnitRev)
                        : "-";

                    AppendWordTableRow(sb, new string[]
                    {
                        m.MarketSemiRoute,
                        m.RequestedMonthDisplay,
                        pYmInfo,
                        pLfInfo,
                        pRevInfo,
                        fwYmInfo,
                        fwLfInfo,
                        fwRevInfo
                    }, false, "F8FAFD", "002554");
                }
                sb.Append("</w:tbl>");

                foreach (UniqueRouteMonthSummary m in uniqueRouteMonths)
                {
                    AppendWordParagraph(sb, string.Format(CultureInfo.InvariantCulture,
                        " • [{0} — {1}]: {2}",
                        m.MarketSemiRoute, m.RequestedMonthDisplay, m.MonthlyNarrative), false, "002554", 19, "F4F8FC");
                }
            }

            int bmId = 10;
            foreach (FareWizardAnalysisResult r in legs)
            {
                bmId++;
                string legAnchor = "leg_" + r.RowNumber.ToString(CultureInfo.InvariantCulture);
                sb.AppendFormat(CultureInfo.InvariantCulture, @"<w:bookmarkStart w:id=""{0}"" w:name=""{1}""/><w:bookmarkEnd w:id=""{0}""/>", bmId, legAnchor);

                string headerFill = r.IsPeakDate ? "96121E" : (r.DisplacedRetailSeats > 0 ? "8A5800" : "0E622D");
                string titleText = string.Format(CultureInfo.InvariantCulture,
                    "SEFER #{0}: {1}  |  Tarih: {2}  |  Acente: {3} ({4} PAX)  |  {5}",
                    r.RowNumber, r.MarketSemiRoute, r.FlightDateText, r.AgencyName, r.RequestedPax, r.PeakBadgeText);

                AppendWordParagraph(sb, titleText, true, "FFFFFF", 21, headerFill);
                AppendWordInternalHyperlinkParagraph(sb, "top_summary", "⬆ Önerilen Ücretler Özetine Dön (Sayfa Başı)", "003B7A", "E8F2FC");

                string decisionLine = string.Format(CultureInfo.InvariantCulture,
                    "KARAR ÖZETİ ➔ Önerilen Base+YR: LOW {0:0} {2} / HIGH {1:0} {2}   |   Parkur Vergisi: +{3:0} USD   |   Vergi Dahil Toplam: LOW {4:0} {2} / HIGH {5:0} {2}",
                    r.RecommendedLowBaseYr, r.RecommendedHighBaseYr, r.Currency, r.RouteTaxUsd, r.RecommendedLowTotalWithTax, r.RecommendedHighTotalWithTax);
                AppendWordParagraph(sb, decisionLine, true, "0E622D", 20, "D4F5DF");

                int pCapDoc = r.PastRealCapacity > 0 ? r.PastRealCapacity : r.AircraftCapacity;
                int fwCapDoc = r.ForwardRealCapacity > 0 ? r.ForwardRealCapacity : r.AircraftCapacity;

                // 1) GÜNLÜK, DOW, BAYRAM VE İKAME METRİK ÖZETİ TABLOSU
                AppendWordParagraph(sb, "📅 1. GÜNLÜK (FLIGHT_YMD), HAFTANIN GÜNÜ (DOW), BAYRAM HAREKETİ VE ATIL KAPASİTE / İKAME TABLOSU", true, "003B7A", 19, "EBF3FC");
                sb.Append(@"<w:tbl><w:tblPr><w:tblW w:w=""5000"" w:type=""pct""/><w:tblBorders>
                  <w:top w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""C5D5EA""/>
                  <w:left w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""C5D5EA""/>
                  <w:bottom w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""C5D5EA""/>
                  <w:right w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""C5D5EA""/>
                  <w:insideH w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""E1EBF5""/>
                  <w:insideV w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""E1EBF5""/>
                </w:tblBorders></w:tblPr>");

                string pastDayStr = r.HasPastDailyMatch
                    ? string.Format(CultureInfo.InvariantCulture, "%{0:0} LF | {1:0} {2} UNIT_REV | CAP/CYCLE={5} Koltuk ({3} Boş • {4})", r.PastDailyLfPct, r.PastDailyUnitRev, r.Currency, r.PastDailyIdleSeats, r.PastDailyMatchedDateText, pCapDoc)
                    : "Tam gün kaydı yok";
                string pastMonthStr = r.HasPastMonthlyMatch
                    ? string.Format(CultureInfo.InvariantCulture, "%{0:0} LF | {1:0} {2} Ort. UNIT_REV (CAP/CYCLE={5} • {3}, {4} sefer)", r.PastMonthlyAvgLfPct, r.PastMonthlyAvgUnitRev, r.Currency, r.PastMonthlyMatchedYm, r.PastMonthlySampleCount, pCapDoc)
                    : "Ay kaydı yok";
                string fwDayStr = r.HasForwardDailyMatch
                    ? string.Format(CultureInfo.InvariantCulture, "%{0:0} Güncel LF | {1:0} {2} UNIT_REV | Kapasite/Konma={5} ({3} Kalan • Grup Sonrası: %{4:0})", r.ForwardDailyLfPct, r.ForwardDailyUnitRev, r.Currency, r.ForwardDailyRemainingSeats, r.PostGroupProjectedLfPct, fwCapDoc)
                    : (r.HasForwardMonthlyMatch ? string.Format(CultureInfo.InvariantCulture, "Ay Ort: %{0:0} LF | {1:0} {2} (Kapasite/Konma={3})", r.ForwardMonthlyAvgLfPct, r.ForwardMonthlyAvgUnitRev, r.Currency, fwCapDoc) : "İleri tarih kaydı yok");
                string displacementStr = string.Format(CultureInfo.InvariantCulture,
                    "Gerçek Kapasite ({3} Koltuk • Talep Payı: %{4:0}) ➔ Atıl: {0} Koltuk | Gruba Ayrılan: {1} PAX | Münferitten İkame (Aşım): {2} PAX",
                    r.ReferenceIdleSeats, r.IdleSeatsUsedByGroup, r.DisplacedRetailSeats, r.AircraftCapacity, r.CabinBlockSharePct);

                string dowCompareStr = string.Format(CultureInfo.InvariantCulture,
                    "{0} | {1}",
                    r.RequestedDayOfWeekName,
                    !string.IsNullOrWhiteSpace(r.PastDowGivenFaresSummary) && r.PastDowGivenFaresSummary != "-" ? r.PastDowGivenFaresSummary : r.PastDowEquivalentDateText);

                string bayramShiftStr = r.IsReligiousHolidayRequest
                    ? (!string.IsNullOrWhiteSpace(r.PastHolidayGivenFaresSummary) && r.PastHolidayGivenFaresSummary != "-"
                        ? r.PastHolidayGivenFaresSummary
                        : r.HolidayMovementPredictionNote)
                    : (r.PastCalendarDateWasHolidayWarning ? r.PastCalendarDateHolidayWarningText : "Normal Sezon (Bayram Kayması Yok)");

                AppendWordTableRow(sb, new string[] { "Geçen Sene Gün Verisi (FLIGHT_YMD)", pastDayStr, "Geçen Sene Ay Ortalaması (FLIGHT_YM)", pastMonthStr }, false, "F8FAFD", "002554");
                AppendWordTableRow(sb, new string[] { "İleri Tarihli Güncel Durum", fwDayStr, "Atıl Kapasite & İkame Analizi", displacementStr }, false, "F8FAFD", "002554");
                AppendWordTableRow(sb, new string[] { "Geçen Sene Aynı Gün (DOW) Analizi", dowCompareStr, "Ramazan/Kurban Bayramı Tahmini & Kıyas", bayramShiftStr }, false, "FFF9E6", "002554");
                AppendWordTableRow(sb, new string[] { "Talebin Tüm Parkurları", r.FullJourneyRoutes, "Havuz Grup Tipi Kırılımı", r.CategoryBreakdownSummary }, false, "F8FAFD", "002554");
                sb.Append("</w:tbl>");

                // Düzenli 4 Başlıklı Analiz Özeti
                string[] lines = (r.YieldCommentary ?? "").Split(new char[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                foreach (string rawLine in lines)
                {
                    string trimmed = rawLine.Trim();
                    if (string.IsNullOrEmpty(trimmed)) continue;
                    bool isSectionHdr = trimmed.StartsWith("1. ") || trimmed.StartsWith("2. ") || trimmed.StartsWith("3. ") || trimmed.StartsWith("4. ");
                    if (isSectionHdr)
                    {
                        AppendWordParagraph(sb, trimmed, true, "003B7A", 19, "EBF3FC");
                    }
                    else
                    {
                        string cleanBullet = trimmed.StartsWith("•") ? trimmed : ("• " + trimmed);
                        AppendWordParagraph(sb, "  " + cleanBullet, false, "152943", 18, null);
                    }
                }

                // Manuel Series Referansları öncelikli olmak üzere havuzdan eşleşen geçmiş kayıtların kompakt tablosu
                List<PastGivenGroupFareRow> combinedRefs = new List<PastGivenGroupFareRow>();
                if (r.MatchedManualReferenceFares != null && r.MatchedManualReferenceFares.Count > 0)
                    combinedRefs.AddRange(r.MatchedManualReferenceFares.Take(6));
                if (r.MatchedPastGivenFares != null && r.MatchedPastGivenFares.Count > 0)
                {
                    foreach (PastGivenGroupFareRow g in r.MatchedPastGivenFares)
                    {
                        if (combinedRefs.Count >= 8) break;
                        if (g != null && !combinedRefs.Contains(g))
                            combinedRefs.Add(g);
                    }
                }

                if (combinedRefs.Count > 0)
                {
                    AppendWordParagraph(sb, "📚 Eşleşen Manuel Series & Havuz Kayıtları (Toplam vs Net Base+YR):", true, "003B7A", 19, "EBF3FC");
                    sb.Append(@"<w:tbl><w:tblPr><w:tblW w:w=""5000"" w:type=""pct""/><w:tblBorders>
                      <w:top w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""B8CCE4""/>
                      <w:left w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""B8CCE4""/>
                      <w:bottom w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""B8CCE4""/>
                      <w:right w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""B8CCE4""/>
                      <w:insideH w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""D4E1F2""/>
                      <w:insideV w:val=""single"" w:sz=""4"" w:space=""0"" w:color=""D4E1F2""/>
                    </w:tblBorders></w:tblPr>");

                    AppendWordTableRow(sb, new string[]
                    {
                        "Kaynak / Dönem", "Talep No", "Statü", "Acente", "Talepteki Tüm Parkurlar", "Kategori / Sınıf",
                        "Uçuş Tarihi", "PAX", "Toplam Ücret", "Vergi ($)", "Net Base+YR"
                    }, true, "1E4E79", "FFFFFF");

                    int pivotYear = r.ParsedFlightDate.HasValue ? r.ParsedFlightDate.Value.Year : DateTime.Today.Year;
                    foreach (PastGivenGroupFareRow g in combinedRefs)
                    {
                        bool isFutureRow = (g.Year >= pivotYear) || (g.ParsedFlightDate.HasValue && g.ParsedFlightDate.Value.Year >= pivotYear);
                        string periodTag = g.IsManualReference ? "⭐ MANUEL SERIES" : (isFutureRow ? "İLERİ TARİH" : "GEÇMİŞ YIL");
                        string stText = !string.IsNullOrWhiteSpace(g.Status) ? g.Status.Trim().ToUpperInvariant() : "PC";
                        AppendWordTableRow(sb, new string[]
                        {
                            periodTag,
                            g.RequestNo,
                            stText,
                            g.AgencyName,
                            !string.IsNullOrWhiteSpace(g.FullRequestRoutes) ? g.FullRequestRoutes : g.MarketSemiRoute,
                            g.GroupCategory + (!string.IsNullOrWhiteSpace(g.ResClass) ? (" (" + g.ResClass + ")") : ""),
                            g.FlightDateText,
                            g.PaxCount.ToString(CultureInfo.InvariantCulture),
                            string.Format(CultureInfo.InvariantCulture, "{0:0} {1}", g.GrossTotalUnitFare > 0 ? g.GrossTotalUnitFare : g.GivenUnitFare, g.Currency),
                            string.Format(CultureInfo.InvariantCulture, "{0:0}$", g.TaxUsd),
                            string.Format(CultureInfo.InvariantCulture, "{0:0} {1}", g.NetBaseYrUnitFare, g.Currency)
                        }, false, isFutureRow ? "FFF9E6" : "FFFFFF", "152943");
                    }
                    sb.Append("</w:tbl>");
                }

                AppendWordInternalHyperlinkParagraph(sb, "top_summary", "⬆ Önerilen Ücretler Özetine Dön (Sayfa Başı)", "003B7A", "E8F2FC");
            }

            sb.Append(@"<w:sectPr><w:pgSz w:w=""16838"" w:h=""11906"" w:orient=""landscape""/><w:pgMar w:top=""720"" w:right=""720"" w:bottom=""720"" w:left=""720""/></w:sectPr>");
            sb.Append("</w:body></w:document>");
            return sb.ToString();
        }

        private static void AppendWordInternalHyperlinkParagraph(StringBuilder sb, string anchorName, string text, string hexColor, string shadingHex)
        {
            sb.Append("<w:p><w:pPr><w:jc w:val=\"right\"/><w:spacing w:before=\"40\" w:after=\"60\"/>");
            if (!string.IsNullOrEmpty(shadingHex))
            {
                sb.AppendFormat(@"<w:shd w:val=""clear"" w:color=""auto"" w:fill=""{0}""/>", shadingHex);
            }
            sb.AppendFormat(@"</w:pPr><w:hyperlink w:anchor=""{0}"" w:history=""1""><w:r><w:rPr><w:b/><w:u w:val=""single""/>", EscapeXml(anchorName));
            if (!string.IsNullOrEmpty(hexColor))
                sb.AppendFormat(@"<w:color w:val=""{0}""/>", hexColor);
            sb.Append(@"<w:sz w:val=""18""/><w:szCs w:val=""18""/></w:rPr><w:t xml:space=""preserve"">");
            sb.Append(EscapeXml(text ?? ""));
            sb.Append("</w:t></w:r></w:hyperlink></w:p>");
        }

        private static void AppendWordTableRowWithRouteLink(StringBuilder sb, string[] cells, int linkColIdx, string anchorName, string fillHex, string textColorHex)
        {
            sb.Append("<w:tr>");
            for (int i = 0; i < cells.Length; i++)
            {
                string cellText = cells[i];
                sb.Append("<w:tc><w:tcPr>");
                if (!string.IsNullOrEmpty(fillHex))
                    sb.AppendFormat(@"<w:shd w:val=""clear"" w:color=""auto"" w:fill=""{0}""/>", fillHex);
                sb.Append("</w:tcPr><w:p><w:pPr><w:spacing w:before=\"40\" w:after=\"40\"/></w:pPr>");
                if (i == linkColIdx && !string.IsNullOrEmpty(anchorName))
                {
                    sb.AppendFormat(@"<w:hyperlink w:anchor=""{0}"" w:history=""1""><w:r><w:rPr><w:b/><w:u w:val=""single""/><w:color w:val=""003B7A""/><w:sz w:val=""17""/><w:szCs w:val=""17""/></w:rPr><w:t xml:space=""preserve"">{1}</w:t></w:r></w:hyperlink>",
                        EscapeXml(anchorName), EscapeXml(cellText ?? ""));
                }
                else
                {
                    sb.Append("<w:r><w:rPr>");
                    if (!string.IsNullOrEmpty(textColorHex)) sb.AppendFormat(@"<w:color w:val=""{0}""/>", textColorHex);
                    sb.Append(@"<w:sz w:val=""17""/><w:szCs w:val=""17""/></w:rPr><w:t xml:space=""preserve"">");
                    sb.Append(EscapeXml(cellText ?? ""));
                    sb.Append("</w:t></w:r>");
                }
                sb.Append("</w:p></w:tc>");
            }
            sb.Append("</w:tr>");
        }

        private static void AppendWordParagraph(StringBuilder sb, string text, bool bold, string hexColor, int halfPtSize, string shadingHex)
        {
            sb.Append("<w:p><w:pPr><w:spacing w:before=\"80\" w:after=\"80\"/>");
            if (!string.IsNullOrEmpty(shadingHex))
            {
                sb.AppendFormat(@"<w:shd w:val=""clear"" w:color=""auto"" w:fill=""{0}""/>", shadingHex);
            }
            sb.Append("</w:pPr><w:r><w:rPr>");
            if (bold) sb.Append("<w:b/>");
            if (!string.IsNullOrEmpty(hexColor)) sb.AppendFormat(@"<w:color w:val=""{0}""/>", hexColor);
            if (halfPtSize > 0) sb.AppendFormat(@"<w:sz w:val=""{0}""/><w:szCs w:val=""{0}""/>", halfPtSize);
            sb.Append("</w:rPr><w:t xml:space=\"preserve\">");
            sb.Append(EscapeXml(text ?? ""));
            sb.Append("</w:t></w:r></w:p>");
        }

        private static void AppendWordTableRow(StringBuilder sb, string[] cells, bool isHeader, string fillHex, string textColorHex)
        {
            sb.Append("<w:tr>");
            foreach (string cellText in cells)
            {
                sb.Append("<w:tc><w:tcPr>");
                if (!string.IsNullOrEmpty(fillHex))
                    sb.AppendFormat(@"<w:shd w:val=""clear"" w:color=""auto"" w:fill=""{0}""/>", fillHex);
                sb.Append("</w:tcPr><w:p><w:pPr><w:spacing w:before=\"40\" w:after=\"40\"/></w:pPr><w:r><w:rPr>");
                if (isHeader) sb.Append("<w:b/>");
                if (!string.IsNullOrEmpty(textColorHex)) sb.AppendFormat(@"<w:color w:val=""{0}""/>", textColorHex);
                sb.Append(@"<w:sz w:val=""17""/><w:szCs w:val=""17""/></w:rPr><w:t xml:space=""preserve"">");
                sb.Append(EscapeXml(cellText ?? ""));
                sb.Append("</w:t></w:r></w:p></w:tc>");
            }
            sb.Append("</w:tr>");
        }

        // =====================================================================
        // 3. SEFER SEFER ANALİZLERİ PDF (.PDF) FORMATINDA İNDİRME (MADDE 3)
        // =====================================================================
        public static void ExportAnalysisToPdf(
            string filePath,
            List<FareWizardAnalysisResult> legResults,
            List<RoundtripFareWizardSummary> rtSummaries = null)
        {
            if (string.IsNullOrWhiteSpace(filePath))
                throw new ArgumentException("Geçerli bir PDF (.pdf) dosya yolu belirtilmedi.");

            List<FareWizardAnalysisResult> safeLegs = legResults ?? new List<FareWizardAnalysisResult>();
            List<RoundtripFareWizardSummary> safeRt = rtSummaries ?? GroupFareWizardEngine.BuildRoundtripSummaries(safeLegs);

            string dir = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                Directory.CreateDirectory(dir);

            if (File.Exists(filePath))
                File.Delete(filePath);

            // Önce kurumsal tasarımlı HTML oluşturup Edge / Chrome headless --print-to-pdf ile yüksek kaliteli PDF üretmeyi dene
            string tempHtmlPath = Path.Combine(Path.GetTempPath(), "ajet_wizard_report_" + Guid.NewGuid().ToString("N") + ".html");
            try
            {
                File.WriteAllText(tempHtmlPath, BuildPrintableHtmlReport(safeLegs, safeRt), new UTF8Encoding(true));
                if (TryPrintHtmlToPdfViaBrowser(tempHtmlPath, filePath) && File.Exists(filePath) && new FileInfo(filePath).Length > 800)
                {
                    return;
                }
            }
            catch { }
            finally
            {
                try { if (File.Exists(tempHtmlPath)) File.Delete(tempHtmlPath); } catch { }
            }

            // Tarayıcı bulunamazsa veya headless yazdırma kullanılamazsa saf C# PDF 1.4 motoru ile doğrudan PDF üret
            WriteNativePdfFallback(filePath, safeLegs, safeRt);
        }

        private static bool TryPrintHtmlToPdfViaBrowser(string htmlPath, string pdfOutputPath)
        {
            string[] candidates = new string[]
            {
                @"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
                @"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
                @"C:\Program Files\Google\Chrome\Application\chrome.exe",
                @"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"
            };

            string browserExe = candidates.FirstOrDefault(File.Exists);
            if (string.IsNullOrEmpty(browserExe))
                return false;

            try
            {
                string fileUri = new Uri(htmlPath).AbsoluteUri;
                string args = string.Format(CultureInfo.InvariantCulture,
                    "--headless --disable-gpu --no-pdf-header-footer --print-to-pdf=\"{0}\" \"{1}\"",
                    pdfOutputPath, fileUri);

                ProcessStartInfo psi = new ProcessStartInfo
                {
                    FileName = browserExe,
                    Arguments = args,
                    CreateNoWindow = true,
                    UseShellExecute = false,
                    WindowStyle = ProcessWindowStyle.Hidden
                };

                using (Process proc = Process.Start(psi))
                {
                    if (proc != null)
                    {
                        proc.WaitForExit(12000);
                        if (!proc.HasExited)
                        {
                            try { proc.Kill(); } catch { }
                        }
                    }
                }

                return File.Exists(pdfOutputPath) && new FileInfo(pdfOutputPath).Length > 800;
            }
            catch
            {
                return false;
            }
        }

        private static string BuildPrintableHtmlReport(List<FareWizardAnalysisResult> legs, List<RoundtripFareWizardSummary> rtSummaries)
        {
            StringBuilder sb = new StringBuilder();
            sb.Append(@"<!DOCTYPE html><html lang=""tr""><head><meta charset=""utf-8""/>
<title>AJet Grup Ücreti Sihirbazı Sefer Bazlı Analiz Raporu</title>
<style>
  @page { size: A4 landscape; margin: 9mm; }
  html { scroll-behavior: smooth; }
  body { font-family: 'Segoe UI', Arial, sans-serif; color: #102542; background: #ffffff; font-size: 10.5px; margin: 0; padding: 0; }
  .banner { background: #002554; color: #ffffff; padding: 11px 15px; border-radius: 6px; margin-bottom: 10px; display: flex; justify-content: space-between; align-items: center; }
  .banner h1 { margin: 0 0 3px 0; font-size: 17px; }
  .banner p { margin: 0; font-size: 10.5px; color: #b8d4f8; }
  .nav-hint { background: #eef6ff; border: 1px solid #9ec5fe; color: #003b7a; padding: 6px 10px; border-radius: 5px; margin-bottom: 10px; font-size: 10.5px; font-weight: 600; }
  h2 { background: #003b7a; color: #ffffff; padding: 7px 12px; font-size: 12.5px; border-radius: 4px; margin: 12px 0 8px 0; display: flex; justify-content: space-between; align-items: center; }
  h3.sub-sec { background: #e6f0fa; color: #002554; border-left: 4px solid #003b7a; padding: 5px 10px; font-size: 11px; margin: 8px 0 6px 0; border-radius: 3px; }
  table { width: 100%; border-collapse: collapse; margin-bottom: 9px; font-size: 10px; }
  th { background: #002554; color: #ffffff; text-align: left; padding: 5px 6px; border: 1px solid #b8cce4; }
  td { padding: 4px 6px; border: 1px solid #d2deee; vertical-align: top; }
  a.nav-link { color: #004494; font-weight: bold; text-decoration: underline; cursor: pointer; }
  a.nav-link:hover { color: #96121e; }
  a.leg-pill { display: inline-block; background: #e7f1ff; color: #003b7a; border: 1px solid #8bb9fe; border-radius: 4px; padding: 2px 6px; margin: 2px 3px 0 0; font-size: 9.5px; font-weight: bold; text-decoration: none; }
  a.leg-pill:hover { background: #003b7a; color: #ffffff; }
  a.back-top-btn { display: inline-block; background: #ffd43b; color: #002554; border: 1px solid #e6b800; border-radius: 4px; padding: 3px 9px; font-size: 10px; font-weight: bold; text-decoration: none; margin-left: 6px; }
  a.back-top-btn.secondary { background: #e8f4fd; color: #003b7a; border-color: #9ec5fe; }
  .card { border: 1.5px solid #003b7a; border-radius: 6px; margin-bottom: 14px; overflow: hidden; }
  .leg-page { page-break-before: always; break-before: page; }
  .card-head { background: #002554; color: #ffffff; padding: 7px 12px; font-weight: bold; font-size: 12px; display: flex; justify-content: space-between; align-items: center; }
  .card-head.peak { background: #96121e; }
  .card-decision { background: #d4f5df; color: #0e622d; padding: 6px 12px; font-weight: bold; font-size: 11px; border-bottom: 1px solid #b2e2c4; display: flex; justify-content: space-between; align-items: center; }
  .card-body { padding: 8px 12px; }
  .card-foot { background: #f4f8fc; border-top: 1px solid #d2deee; padding: 5px 12px; text-align: right; }
  .monthly-box { background: #f8fbff; border: 1px solid #b8d4f8; border-radius: 5px; padding: 7px 10px; margin-bottom: 8px; }
  .monthly-narrative { background: #fff9db; border-left: 4px solid #f08c00; padding: 6px 9px; font-size: 10px; color: #2b2b2b; margin-top: 5px; border-radius: 3px; line-height: 1.42; }
  .bullet { margin: 2.5px 0; line-height: 1.42; }
</style></head><body>");

            sb.AppendFormat(CultureInfo.InvariantCulture,
                @"<div id=""top-summary"" class=""banner""><div><h1>AJET GRUP ÜCRETİ ÇALIŞMA SİHİRBAZI — SEFER BAZLI DETAYLI ANALİZ RAPORU</h1>
                <p>Oluşturulma Tarihi: {0:dd.MM.yyyy HH:mm} | Toplam Analiz Edilen Sefer: {1} | Roundtrip Grup Sayısı: {2}</p></div>
                <div><a class=""back-top-btn secondary"" href=""#monthly-overview"">📊 Bacak Bazlı Aylık Analiz Tablosuna Git ⬇</a></div></div>",
                DateTime.Now, legs.Count, rtSummaries.Count);

            sb.Append(@"<div class=""nav-hint"">💡 HIZLI GEZİNME (İNTERAKTİF PDF): Aşağıdaki <b>Önerilen Ücretler Özeti</b> tablosunda herhangi bir <b>Parkur</b> veya <b>Sefer</b> bağlantısına mouse ile tıkladığınızda doğrudan o parkurun analiz sayfasına atlarsınız. Her parkur analiz sayfasının sağ üst ve sağ alt köşesindeki <b>""⬆ Önerilen Ücretler Özetine Dön (Sayfa Başı)""</b> butonuna tıklayarak tekrar bu özet tablosuna dönebilirsiniz.</div>");

            if (rtSummaries.Count > 0)
            {
                sb.Append("<h2><span>1. ROUNDTRIP (GİDİŞ-DÖNÜŞ) VE YOLCULUK BAZLI ÖNERİLEN ÜCRETLER ÖZETİ (LOW &amp; HIGH)</span><span style='font-size:10px;font-weight:normal;color:#ffd43b;'>🔍 Parkur üzerine tıklayarak ilgili analiz sayfasına atlayabilirsiniz</span></h2>");
                sb.Append("<table><thead><tr><th>Talep No</th><th>Acente</th><th>Roundtrip Parkur &amp; Sefer Analiz Linkleri (Tıkla ➔ Git)</th><th>Gidiş / Dönüş Tarihleri</th><th>PAX</th><th>Gidiş Base+YR<br/>(LOW / HIGH)</th><th>Dönüş Base+YR<br/>(LOW / HIGH)</th><th>ÖNERİLEN Base+YR<br/>(LOW / HIGH)</th><th>Vergi ($)</th><th>VERGİ DAHİL TOPLAM<br/>(LOW / HIGH)</th></tr></thead><tbody>");
                foreach (RoundtripFareWizardSummary rt in rtSummaries)
                {
                    string dates = rt.InboundDateText != "-" ? (rt.OutboundDateText + " ➔ " + rt.InboundDateText) : rt.OutboundDateText;
                    int firstLegRow = (rt.LegResults != null && rt.LegResults.Count > 0) ? rt.LegResults[0].RowNumber : 1;
                    int secondLegRow = (rt.LegResults != null && rt.LegResults.Count > 1) ? rt.LegResults[1].RowNumber : firstLegRow;

                    StringBuilder legLinksHtml = new StringBuilder();
                    legLinksHtml.AppendFormat(CultureInfo.InvariantCulture,
                        @"<div><a class=""nav-link"" href=""#leg-{0}"">🔗 {1} (Analize Git ➔)</a></div>",
                        firstLegRow, EscapeXml(rt.RoundtripRouteCode));

                    if (rt.LegResults != null && rt.LegResults.Count > 0)
                    {
                        legLinksHtml.Append("<div style='margin-top:2px;'>");
                        foreach (FareWizardAnalysisResult legMatch in rt.LegResults)
                        {
                            if (legMatch != null)
                            {
                                legLinksHtml.AppendFormat(CultureInfo.InvariantCulture,
                                    @"<a class=""leg-pill"" href=""#leg-{0}"">Sefer #{0}: {1} ({2})</a>",
                                    legMatch.RowNumber, EscapeXml(legMatch.MarketSemiRoute), EscapeXml(legMatch.FlightDateText));
                            }
                        }
                        legLinksHtml.Append("</div>");
                    }

                    string outCellHtml = string.Format(CultureInfo.InvariantCulture,
                        @"<a class=""nav-link"" href=""#leg-{0}"">L:{1:0} / H:{2:0} {3}</a><br/><span style='font-size:9px;color:#555;'>({4})</span>",
                        firstLegRow, rt.OutboundLowBaseYr, rt.OutboundHighBaseYr, EscapeXml(rt.Currency), EscapeXml(rt.OutboundRoute));

                    string inCellHtml = rt.InboundRoute != "-"
                        ? string.Format(CultureInfo.InvariantCulture,
                            @"<a class=""nav-link"" href=""#leg-{0}"">L:{1:0} / H:{2:0} {3}</a><br/><span style='font-size:9px;color:#555;'>({4})</span>",
                            secondLegRow, rt.InboundLowBaseYr, rt.InboundHighBaseYr, EscapeXml(rt.Currency), EscapeXml(rt.InboundRoute))
                        : "-";

                    sb.AppendFormat(CultureInfo.InvariantCulture,
                        "<tr><td>{0}</td><td><b>{1}</b></td><td>{2}</td><td>{3}</td><td>{4}</td><td>{5}</td><td>{6}</td><td style='background:#d4f5df;font-weight:bold;color:#0e622d;'><a class=\"nav-link\" style='color:#0e622d;' href=\"#leg-{7}\">LOW: {8:0} | HIGH: {9:0} {10}</a></td><td>{11:0} USD</td><td style='background:#e8f4fd;font-weight:bold;'>LOW: {12:0} | HIGH: {13:0} {10}</td></tr>",
                        EscapeXml(rt.RefNo), EscapeXml(rt.AgencyName), legLinksHtml.ToString(), EscapeXml(dates),
                        rt.PaxCount, outCellHtml, inCellHtml,
                        firstLegRow, rt.RoundtripLowBaseYr, rt.RoundtripHighBaseYr, EscapeXml(rt.Currency), rt.TotalTaxUsd, rt.RoundtripLowTotalWithTax, rt.RoundtripHighTotalWithTax);
                }
                sb.Append("</tbody></table>");
            }

            // 2. BÖLÜM: EN BAŞTA SEFERLERDEN BAĞIMSIZ PARKUR VE AY BAZLI TEKİL AYLIK ANALİZ TABLOSU VE ANLATIMI
            List<UniqueRouteMonthSummary> uniqueRouteMonths = GroupFareWizardEngine.BuildUniqueRouteMonthSummaries(legs);
            sb.Append(@"<h2 id=""monthly-overview""><span>2. BACAK BAZLI ANALİZ — 2.A: BACAK BAZLI AYLIK ANALİZ (PARKUR VE TALEP EDİLEN AYLAR BAZINDA SEFERLERDEN BAĞIMSIZ TEKİL TABLO)</span><a class=""back-top-btn"" href=""#top-summary"">⬆ Önerilen Ücretler Özetine Dön (Sayfa Başı)</a></h2>");
            sb.Append(@"<div class=""monthly-box"">");
            sb.Append("<p style='margin:0 0 6px 0;font-weight:bold;color:#002554;'>📊 BACAK BAZLI AYLIK ANALİZ (SEFERLERDEN BAĞIMSIZ TEKİL TABLO): Aşağıdaki tabloda her bir sefer için ayrı ayrı tekrar etmek yerine, taleplerde yer alan parkurların talep edilen aylara göre (ör. Temmuz, Ağustos, Eylül) <b>Geçmiş Dönem Aylık Verileri</b> (CAP/CYCLE gerçek kapasite, sefer sayısı, aylık doluluk ve birim gelir, havuz ortalaması) ile <b>İleri Tarihli Aylık Verileri</b> (Kapasite/Konma gerçek kapasite, konma sayısı, güncel aylık doluluk ve birim gelir) tek bir tabloda özetlenmiştir.</p>");
            sb.Append("<table><thead><tr><th>Parkur</th><th>Talep Edilen Ay</th><th>GEÇMİŞ DÖNEM AYLIK<br/>(Ay | Sefer | Gerçek Kapasite)</th><th>GEÇMİŞ AYLIK DOLULUK &amp; KOLTUK<br/>(Dolu/Boş | Ort. LF | Min–Max LF)</th><th>GEÇMİŞ AYLIK BİRİM GELİR &amp; HAVUZ<br/>(Ort. Birim Gelir | Havuz Base+YR)</th><th>İLERİ TARİHLİ AYLIK<br/>(Ay | Konma | Gerçek Kapasite)</th><th>İLERİ AYLIK DOLULUK &amp; KOLTUK<br/>(Satılan/Boş | Ort. LF | Min–Max LF)</th><th>İLERİ AYLIK BİRİM GELİR<br/>(Güncel Ort. | Min–Max)</th></tr></thead><tbody>");
            foreach (UniqueRouteMonthSummary m in uniqueRouteMonths)
            {
                string pastMonthCol1 = m.HasPastMonthlyMatch
                    ? string.Format(CultureInfo.InvariantCulture, "<b>{0}</b><br/>{1} sefer | Kap: <b>{2} koltuk</b>", EscapeXml(m.PastMatchedMonthDisplay), m.PastTotalCycle, m.PastRealCapacity)
                    : "Geçmiş aylık veri yok";
                string pastMonthCol2 = m.HasPastMonthlyMatch
                    ? string.Format(CultureInfo.InvariantCulture, "{0} Dolu / {1} Boş<br/>Ort: <b>%{2:0}</b> (%{3:0}–%{4:0})", m.PastSoldSeats, m.PastIdleSeats, m.PastAvgLfPct, m.PastMinLfPct, m.PastMaxLfPct)
                    : "-";
                string pastMonthCol3 = m.HasPastMonthlyMatch
                    ? string.Format(CultureInfo.InvariantCulture, "Birim Gelir: <b>{0:0} {1}</b> ({2:0}–{3:0})<br/>Havuz ({4} talep): <b>{5}</b>",
                        m.PastAvgUnitRev, EscapeXml(m.Currency), m.PastMinUnitRev, m.PastMaxUnitRev, m.PastGivenCount,
                        m.PastGivenCount > 0 ? string.Format(CultureInfo.InvariantCulture, "{0:0} {1} Base+YR", m.PastGivenAvgBaseYr, EscapeXml(m.Currency)) : "-")
                    : "-";

                string fwdMonthCol1 = m.HasForwardMonthlyMatch
                    ? string.Format(CultureInfo.InvariantCulture, "<b>{0}</b><br/>{1} konma | Kap: <b>{2} koltuk</b>", EscapeXml(m.ForwardMatchedMonthDisplay), m.ForwardTotalCycle, m.ForwardRealCapacity)
                    : "İleri aylık veri yok";
                string fwdMonthCol2 = m.HasForwardMonthlyMatch
                    ? string.Format(CultureInfo.InvariantCulture, "{0} Satılan / {1} Boş<br/>Ort: <b>%{2:0}</b> (%{3:0}–%{4:0})", m.ForwardSoldSeats, m.ForwardRemainingSeats, m.ForwardAvgLfPct, m.ForwardMinLfPct, m.ForwardMaxLfPct)
                    : "-";
                string fwdMonthCol3 = m.HasForwardMonthlyMatch
                    ? string.Format(CultureInfo.InvariantCulture, "Birim Gelir: <b>{0:0} {1}</b> ({2:0}–{3:0}){4}",
                        m.ForwardAvgUnitRev, EscapeXml(m.Currency), m.ForwardMinUnitRev, m.ForwardMaxUnitRev,
                        m.ForwardGivenCount > 0 ? string.Format(CultureInfo.InvariantCulture, "<br/>İleri Havuz ({0}): <b>{1:0} {2}</b>", m.ForwardGivenCount, m.ForwardGivenAvgBaseYr, EscapeXml(m.Currency)) : "")
                    : "-";

                sb.AppendFormat(CultureInfo.InvariantCulture,
                    "<tr><td><b>{0}</b></td><td><b>{1}</b></td><td>{2}</td><td>{3}</td><td>{4}</td><td>{5}</td><td>{6}</td><td>{7}</td></tr>",
                    EscapeXml(m.MarketSemiRoute), EscapeXml(m.RequestedMonthDisplay),
                    pastMonthCol1, pastMonthCol2, pastMonthCol3,
                    fwdMonthCol1, fwdMonthCol2, fwdMonthCol3);
            }
            sb.Append("</tbody></table>");

            // Parkur & Ay Bazlı Tekil Sözel Değerlendirme
            sb.Append("<div class='monthly-narrative'><b>📝 BACAK &amp; AY BAZLI AYLIK ANALİZ ANLATIMI (SEFERLERDEN BAĞIMSIZ GEÇMİŞ DÖNEM &amp; İLERİ TARİHLİ AYLIK KARŞILAŞTIRMA):</b><br/>");
            foreach (UniqueRouteMonthSummary m in uniqueRouteMonths)
            {
                sb.AppendFormat(CultureInfo.InvariantCulture,
                    @"<div style='margin-top:3px;'>• <b>[{0} — {1}]</b>: {2}</div>",
                    EscapeXml(m.MarketSemiRoute), EscapeXml(m.RequestedMonthDisplay), EscapeXml(m.MonthlyNarrative));
            }
            sb.Append("</div></div>");

            // 2.B: HER SEFER İÇİN AYRI SAYFADA GÜNLÜK / DOW / TATİL / HAVUZ DETAYLI ANALİZ KARTI
            foreach (FareWizardAnalysisResult r in legs)
            {
                sb.AppendFormat(CultureInfo.InvariantCulture, @"<div class=""card leg-page"" id=""leg-{0}"">", r.RowNumber);
                sb.AppendFormat(CultureInfo.InvariantCulture,
                    @"<div class=""card-head {0}""><span>SEFER #{1}: {2} ({3}) | Tarih: {4} | Acente: {5} ({6} PAX) | {7}</span><span><a class=""back-top-btn secondary"" href=""#monthly-overview"">📊 Aylık Analiz Tablosu</a><a class=""back-top-btn"" href=""#top-summary"">⬆ Önerilen Ücretler Özetine Dön (Sayfa Başı)</a></span></div>",
                    r.IsPeakDate ? "peak" : "", r.RowNumber, EscapeXml(r.MarketSemiRoute), EscapeXml(r.FullJourneyRoutes),
                    EscapeXml(r.FlightDateText), EscapeXml(r.AgencyName), r.RequestedPax, EscapeXml(r.PeakBadgeText));

                sb.AppendFormat(CultureInfo.InvariantCulture,
                    @"<div class=""card-decision""><span>ANA KARAR ➔ Önerilen Base+YR: LOW {0:0} {2} / HIGH {1:0} {2}  |  Parkur Vergisi: +{3:0} USD  |  Vergi Dahil Toplam: LOW {4:0} {2} / HIGH {5:0} {2}</span><span style='font-size:10px;color:#002554;'>Gerçek Uçak Kapasitesi: Geçmiş {6:0} / İleri {7:0} koltuk (Grup Kap. Payı: %{8:0})</span></div>",
                    r.RecommendedLowBaseYr, r.RecommendedHighBaseYr, EscapeXml(r.Currency), r.RouteTaxUsd, r.RecommendedLowTotalWithTax, r.RecommendedHighTotalWithTax,
                    r.PastRealCapacity > 0 ? r.PastRealCapacity : (double)r.AircraftCapacity,
                    r.ForwardRealCapacity > 0 ? r.ForwardRealCapacity : (double)r.AircraftCapacity,
                    r.CabinBlockSharePct);

                sb.Append(@"<div class=""card-body"">");

                // Düzenli 4 Başlıklı Analiz Özeti
                string[] lines = (r.YieldCommentary ?? "").Split(new char[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                foreach (string rawLine in lines)
                {
                    string trimmed = rawLine.Trim();
                    if (string.IsNullOrEmpty(trimmed)) continue;
                    bool isSectionHdr = trimmed.StartsWith("1. ") || trimmed.StartsWith("2. ") || trimmed.StartsWith("3. ") || trimmed.StartsWith("4. ");
                    if (isSectionHdr)
                    {
                        sb.AppendFormat(@"<h3 class=""sub-sec"" style=""margin-top:6px;margin-bottom:3px;"">{0}</h3>", EscapeXml(trimmed));
                    }
                    else
                    {
                        string cleanBullet = trimmed.StartsWith("•") ? trimmed : ("• " + trimmed);
                        sb.AppendFormat(@"<div class=""bullet"">{0}</div>", EscapeXml(cleanBullet));
                    }
                }

                List<PastGivenGroupFareRow> combinedHtmlRefs = new List<PastGivenGroupFareRow>();
                if (r.MatchedManualReferenceFares != null && r.MatchedManualReferenceFares.Count > 0)
                    combinedHtmlRefs.AddRange(r.MatchedManualReferenceFares.Take(6));
                if (r.MatchedPastGivenFares != null && r.MatchedPastGivenFares.Count > 0)
                {
                    foreach (PastGivenGroupFareRow g in r.MatchedPastGivenFares)
                    {
                        if (combinedHtmlRefs.Count >= 8) break;
                        if (g != null && !combinedHtmlRefs.Contains(g))
                            combinedHtmlRefs.Add(g);
                    }
                }

                if (combinedHtmlRefs.Count > 0)
                {
                    sb.Append(@"<h3 class=""sub-sec"">🗂️ EŞLEŞEN MANUEL SERIES &amp; HAVUZ KAYITLARI</h3>");
                    sb.Append("<table style='margin-top:4px;'><thead><tr><th>Kaynak</th><th>Talep No</th><th>Statü</th><th>Acente</th><th>Talepteki Tüm Parkurlar</th><th>Kategori / Sınıf</th><th>Tarih</th><th>PAX</th><th>Toplam Ücret</th><th>Vergi ($)</th><th>Net Base+YR</th></tr></thead><tbody>");
                    int pivotYear = r.ParsedFlightDate.HasValue ? r.ParsedFlightDate.Value.Year : DateTime.Today.Year;
                    foreach (PastGivenGroupFareRow g in combinedHtmlRefs)
                    {
                        bool isFutureRow = (g.Year >= pivotYear) || (g.ParsedFlightDate.HasValue && g.ParsedFlightDate.Value.Year >= pivotYear);
                        string stCode = !string.IsNullOrWhiteSpace(g.Status) ? g.Status.Trim().ToUpperInvariant() : "PC";
                        string rowStyle = g.IsManualReference ? " style='background:#fff8db;'" : "";
                        sb.AppendFormat(CultureInfo.InvariantCulture,
                            "<tr{13}><td><b>{0}</b></td><td>{1}</td><td><b>{2}</b></td><td>{3}</td><td><b>{4}</b></td><td>{5} ({6})</td><td>{7}</td><td>{8}</td><td>{9:0} {10}</td><td>{11:0}$</td><td style='font-weight:bold;color:#0e622d;'>{12:0} {10}</td></tr>",
                            g.IsManualReference ? "⭐ MANUEL SERIES" : (isFutureRow ? "İLERİ TARİH" : "GEÇMİŞ YIL"),
                            EscapeXml(g.RequestNo), EscapeXml(stCode), EscapeXml(g.AgencyName),
                            EscapeXml(!string.IsNullOrWhiteSpace(g.FullRequestRoutes) ? g.FullRequestRoutes : g.MarketSemiRoute),
                            EscapeXml(g.GroupCategory), EscapeXml(g.ResClass), EscapeXml(g.FlightDateText),
                            g.PaxCount,
                            g.GrossTotalUnitFare > 0 ? g.GrossTotalUnitFare : g.GivenUnitFare, EscapeXml(g.Currency),
                            g.TaxUsd, g.NetBaseYrUnitFare, rowStyle);
                    }
                    sb.Append("</tbody></table>");
                }

                sb.Append("</div>");
                sb.AppendFormat(CultureInfo.InvariantCulture,
                    @"<div class=""card-foot""><a class=""back-top-btn secondary"" href=""#monthly-overview"">📊 Bacak Bazlı Aylık Analiz Tablosuna Dön</a> <a class=""back-top-btn"" href=""#top-summary"">⬆ Önerilen Ücretler Özetine Dön (Sayfa Başı)</a></div></div>");
            }

            sb.Append("</body></html>");
            return sb.ToString();
        }

        private static void WriteNativePdfFallback(string filePath, List<FareWizardAnalysisResult> legs, List<RoundtripFareWizardSummary> rtSummaries)
        {
            // Sayfa 0: Önerilen Ücretler Özeti + Seferlerden Bağımsız Parkur & Ay Bazlı Tekil Aylık Analiz Tablosu
            // Sayfa 1..N: Her parkur (sefer) için ayrı sayfa (geri dönüş linki ile)
            List<List<string>> pages = new List<List<string>>();
            List<UniqueRouteMonthSummary> uniqueRouteMonths = GroupFareWizardEngine.BuildUniqueRouteMonthSummaries(legs);

            List<string> summaryPage = new List<string>();
            summaryPage.Add("FARE WIZARD - SEFER BAZLI DETAYLI ANALIZ RAPORU (INTERAKTIF PDF)");
            summaryPage.Add(string.Format(CultureInfo.InvariantCulture, "Tarih: {0:dd.MM.yyyy HH:mm} | Toplam Sefer: {1} | Roundtrip Grup: {2}", DateTime.Now, legs.Count, rtSummaries.Count));
            summaryPage.Add("==========================================================================================================");
            summaryPage.Add("1. ONERILEN UCRETLER OZETI (Parkur satirina tiklayarak ilgili analiz sayfasina atlayabilirsiniz):");

            foreach (RoundtripFareWizardSummary rt in rtSummaries)
            {
                summaryPage.Add(string.Format(CultureInfo.InvariantCulture,
                    "  [TIKLA->GIT] [{0}] {1} | {2} ({3} PAX) -> Gidis: L:{4:0}/H:{5:0} + Donus: L:{6:0}/H:{7:0} = ONERILEN Base+YR: LOW {8:0} / HIGH {9:0} {10} (+Vergi {11:0}$ = LOW {12:0} / HIGH {13:0} {10})",
                    rt.RefNo, rt.AgencyName, rt.RoundtripRouteCode, rt.PaxCount,
                    rt.OutboundLowBaseYr, rt.OutboundHighBaseYr, rt.InboundLowBaseYr, rt.InboundHighBaseYr,
                    rt.RoundtripLowBaseYr, rt.RoundtripHighBaseYr, rt.Currency, rt.TotalTaxUsd, rt.RoundtripLowTotalWithTax, rt.RoundtripHighTotalWithTax));
            }
            summaryPage.Add("----------------------------------------------------------------------------------------------------------");
            summaryPage.Add("2.A BACAK BAZLI AYLIK ANALIZ (SEFERLERDEN BAGIMSIZ PARKUR VE AY BAZLI TEKIL TABLO):");
            foreach (UniqueRouteMonthSummary m in uniqueRouteMonths)
            {
                summaryPage.Add(string.Format(CultureInfo.InvariantCulture,
                    "  * [{0} | {1}] Gecmis Ay ({2}): Sefer={3}, Kap={4}, LF=%{5:0}, Rev={6:0}$ | Ileri Ay ({7}): Konma={8}, Kap={9}, LF=%{10:0}, Rev={11:0}$",
                    m.MarketSemiRoute, m.RequestedMonthDisplay,
                    m.PastMatchedYm, m.PastTotalCycle, m.PastRealCapacity, m.PastAvgLfPct, m.PastAvgUnitRev,
                    m.ForwardMatchedYm, m.ForwardTotalCycle, m.ForwardRealCapacity, m.ForwardAvgLfPct, m.ForwardAvgUnitRev));
            }
            pages.Add(summaryPage);

            foreach (FareWizardAnalysisResult r in legs)
            {
                List<string> legLines = new List<string>();
                legLines.Add(string.Format(CultureInfo.InvariantCulture,
                    "SEFER #{0}: {1} ({2}) | Tarih: {3} | Acente: {4} ({5} PAX)   [USTE DON: ONERILEN UCRETLER OZETI (SAYFA 1)]",
                    r.RowNumber, r.MarketSemiRoute, r.FullJourneyRoutes, r.FlightDateText, r.AgencyName, r.RequestedPax));
                legLines.Add("==========================================================================================================");
                string[] commLines = (r.YieldCommentary ?? "").Split(new char[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                foreach (string cl in commLines)
                {
                    string t = cl.Trim();
                    bool isHdr = t.StartsWith("1. ") || t.StartsWith("2. ") || t.StartsWith("3. ") || t.StartsWith("4. ");
                    if (isHdr && legLines.Count > 2)
                        legLines.Add("");
                    foreach (string wrapped in WrapAsciiText(ToAsciiSafe(t), 106))
                        legLines.Add(isHdr ? wrapped : ("   " + wrapped));
                }
                pages.Add(legLines.Take(42).ToList());
            }

            using (FileStream fs = new FileStream(filePath, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                List<long> offsets = new List<long>();
                WriteAscii(fs, "%PDF-1.4\n");

                int pageCount = pages.Count;
                // Her sayfa için 3 obje ayırıyoruz: pageObj, contentObj, annotObj
                int fontObjId = 3 + pageCount * 3;
                int totalObjects = fontObjId;

                // Obj 1: Catalog
                offsets.Add(fs.Position);
                WriteAscii(fs, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");

                // Obj 2: Pages
                offsets.Add(fs.Position);
                StringBuilder kids = new StringBuilder();
                for (int p = 0; p < pageCount; p++)
                {
                    if (p > 0) kids.Append(' ');
                    kids.AppendFormat(CultureInfo.InvariantCulture, "{0} 0 R", 3 + p * 3);
                }
                WriteAscii(fs, string.Format(CultureInfo.InvariantCulture,
                    "2 0 obj\n<< /Type /Pages /Kids [{0}] /Count {1} >>\nendobj\n", kids.ToString(), pageCount));

                for (int p = 0; p < pageCount; p++)
                {
                    int pageObjId = 3 + p * 3;
                    int contentObjId = pageObjId + 1;
                    int annotObjId = pageObjId + 2;

                    // Page obj with interactive link annotation
                    offsets.Add(fs.Position);
                    WriteAscii(fs, string.Format(CultureInfo.InvariantCulture,
                        "{0} 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 842 595] /Resources << /Font << /F1 {1} 0 R >> >> /Contents {2} 0 R /Annots [{3} 0 R] >>\nendobj\n",
                        pageObjId, fontObjId, contentObjId, annotObjId));

                    StringBuilder contentSb = new StringBuilder();
                    contentSb.Append("BT\n/F1 8.5 Tf\n11.5 TL\n28 565 Td\n");
                    foreach (string line in pages[p])
                    {
                        string safeLine = ToAsciiSafe(line).Replace("\\", "\\\\").Replace("(", "\\(").Replace(")", "\\)");
                        contentSb.AppendFormat("({0}) Tj\nT*\n", safeLine);
                    }
                    contentSb.Append("ET\n");
                    byte[] streamBytes = Encoding.ASCII.GetBytes(contentSb.ToString());

                    offsets.Add(fs.Position);
                    WriteAscii(fs, string.Format(CultureInfo.InvariantCulture,
                        "{0} 0 obj\n<< /Length {1} >>\nstream\n", contentObjId, streamBytes.Length));
                    fs.Write(streamBytes, 0, streamBytes.Length);
                    WriteAscii(fs, "\nendstream\nendobj\n");

                    // Annot obj: Sayfa 0 ise ilk bacağın sayfasına (sayfa 1) link; Sayfa >=1 ise Özet sayfasına (sayfa 0 = obj 3) geri dönüş linki
                    int targetPageObjId = (p == 0 && pageCount > 1) ? 6 : 3;
                    offsets.Add(fs.Position);
                    WriteAscii(fs, string.Format(CultureInfo.InvariantCulture,
                        "{0} 0 obj\n<< /Type /Annot /Subtype /Link /Rect [25 420 815 575] /Border [0 0 0] /Dest [{1} 0 R /XYZ null null null] >>\nendobj\n",
                        annotObjId, targetPageObjId));
                }

                // Font obj
                offsets.Add(fs.Position);
                WriteAscii(fs, string.Format(CultureInfo.InvariantCulture,
                    "{0} 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n", fontObjId));

                long xrefPos = fs.Position;
                WriteAscii(fs, string.Format(CultureInfo.InvariantCulture, "xref\n0 {0}\n0000000000 65535 f \n", totalObjects + 1));
                foreach (long off in offsets)
                {
                    WriteAscii(fs, string.Format(CultureInfo.InvariantCulture, "{0:D10} 00000 n \n", off));
                }
                WriteAscii(fs, string.Format(CultureInfo.InvariantCulture,
                    "trailer\n<< /Size {0} /Root 1 0 R >>\nstartxref\n{1}\n%%EOF\n", totalObjects + 1, xrefPos));
            }
        }

        private static List<string> WrapAsciiText(string text, int maxLen)
        {
            List<string> lines = new List<string>();
            if (string.IsNullOrEmpty(text)) return lines;
            string rem = text.Trim();
            while (rem.Length > maxLen)
            {
                int cut = rem.LastIndexOf(' ', maxLen);
                if (cut <= 20) cut = maxLen;
                lines.Add(rem.Substring(0, cut).Trim());
                rem = rem.Substring(cut).Trim();
            }
            if (rem.Length > 0) lines.Add(rem);
            return lines;
        }

        private static string ToAsciiSafe(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            string norm = s
                .Replace("İ", "I").Replace("ı", "i")
                .Replace("Ş", "S").Replace("ş", "s")
                .Replace("Ğ", "G").Replace("ğ", "g")
                .Replace("Ü", "U").Replace("ü", "u")
                .Replace("Ö", "O").Replace("ö", "o")
                .Replace("Ç", "C").Replace("ç", "c")
                .Replace("➔", "->").Replace("•", "*");
            StringBuilder sb = new StringBuilder(norm.Length);
            foreach (char ch in norm)
            {
                if (ch >= 32 && ch <= 126) sb.Append(ch);
                else sb.Append(' ');
            }
            return sb.ToString();
        }

        private static void WriteAscii(Stream s, string text)
        {
            byte[] b = Encoding.ASCII.GetBytes(text);
            s.Write(b, 0, b.Length);
        }

        private static void WriteZipEntry(ZipArchive zip, string entryName, string content)
        {
            ZipArchiveEntry e = zip.CreateEntry(entryName, CompressionLevel.Optimal);
            using (Stream s = e.Open())
            using (StreamWriter sw = new StreamWriter(s, new UTF8Encoding(false)))
            {
                sw.Write(content);
            }
        }

        private static void AppendXlsxStr(StringBuilder sb, int row, int col, string val)
        {
            string cRef = ColIndexToLetters(col) + row.ToString(CultureInfo.InvariantCulture);
            sb.AppendFormat(@"<c r=""{0}"" t=""inlineStr""><is><t>{1}</t></is></c>", cRef, EscapeXml(val ?? ""));
        }

        private static void AppendXlsxNum(StringBuilder sb, int row, int col, double val)
        {
            string cRef = ColIndexToLetters(col) + row.ToString(CultureInfo.InvariantCulture);
            sb.AppendFormat(CultureInfo.InvariantCulture, @"<c r=""{0}""><v>{1:0.##}</v></c>", cRef, val);
        }

        private static string ColIndexToLetters(int colIdx)
        {
            int div = colIdx + 1;
            string name = "";
            while (div > 0)
            {
                int mod = (div - 1) % 26;
                name = Convert.ToChar('A' + mod) + name;
                div = (div - mod) / 26;
            }
            return name;
        }

        private static int LettersToColIndex(string cellRef)
        {
            int col = 0;
            for (int i = 0; i < cellRef.Length; i++)
            {
                char ch = cellRef[i];
                if (ch >= 'A' && ch <= 'Z') col = col * 26 + (ch - 'A' + 1);
                else if (ch >= 'a' && ch <= 'z') col = col * 26 + (ch - 'a' + 1);
                else break;
            }
            return col > 0 ? col - 1 : 0;
        }

        private static string EscapeXml(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            StringBuilder sb = new StringBuilder(s.Length);
            foreach (char ch in s)
            {
                if (ch == '&') sb.Append("&amp;");
                else if (ch == '<') sb.Append("&lt;");
                else if (ch == '>') sb.Append("&gt;");
                else if (ch == '"') sb.Append("&quot;");
                else if (ch == '\'') sb.Append("&apos;");
                else if (ch == '\t' || ch == '\r' || ch == '\n' || ch >= 0x20)
                    sb.Append(ch);
            }
            return sb.ToString();
        }
    }
}
