using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace FareWizard
{
    public static partial class GroupFareWizardEngine
    {
        public static List<AgencyFareRequestInput> ParseAgencyRequestFile(string filePath)
        {
            List<KeyValuePair<int, List<string>>> rows = ReadAnyTabularRows(filePath);
            return ExtractAgencyRequestsFromRows(rows);
        }

        public static List<AgencyFareRequestInput> ParseAgencyRequestClipboardText(string rawText)
        {
            List<KeyValuePair<int, List<string>>> rows = new List<KeyValuePair<int, List<string>>>();
            if (string.IsNullOrWhiteSpace(rawText))
                return new List<AgencyFareRequestInput>();

            string[] lines = rawText.Split(new string[] { "\r\n", "\n", "\r" }, StringSplitOptions.RemoveEmptyEntries);
            int rNum = 0;
            foreach (string line in lines)
            {
                if (string.IsNullOrWhiteSpace(line)) continue;
                rNum++;
                char sep = line.Contains("\t") ? '\t' : (line.Contains(";") ? ';' : ',');
                string[] parts = line.Split(sep);
                List<string> cells = new List<string>();
                foreach (string p in parts)
                    cells.Add((p ?? "").Trim().Trim('"'));
                rows.Add(new KeyValuePair<int, List<string>>(rNum, cells));
            }
            return ExtractAgencyRequestsFromRows(rows);
        }

        private static List<AgencyFareRequestInput> ExtractAgencyRequestsFromRows(List<KeyValuePair<int, List<string>>> rows)
        {
            List<AgencyFareRequestInput> list = new List<AgencyFareRequestInput>();
            if (rows == null || rows.Count == 0)
                return list;

            int headerIdx = -1;
            int colRef = -1, colAgency = -1, colPax = -1, colBaseYr = -1, colPnr = -1, colNotes = -1;
            int colRoute = -1;
            int colDate1 = -1, colFlt1 = -1, colDep1 = -1, colArr1 = -1, colCls1 = -1;
            int colFlt2 = -1, colDep2 = -1, colArr2 = -1, colCls2 = -1;
            int colDate2 = -1, colFlt3 = -1, colDep3 = -1, colArr3 = -1, colCls3 = -1;
            int colFlt4 = -1, colDep4 = -1, colArr4 = -1, colCls4 = -1;

            int maxScan = Math.Min(rows.Count, 200);
            for (int r = 0; r < maxScan; r++)
            {
                List<string> cells = rows[r].Value;
                if (cells == null || cells.Count == 0) continue;

                int cRef = -1, cAgt = -1, cPax = -1, cBaseYr = -1, cPnr = -1, cNotes = -1, cRoute = -1;
                int cDt1 = -1, cF1 = -1, cD1 = -1, cA1 = -1, cCl1 = -1;
                int cF2 = -1, cD2 = -1, cA2 = -1, cCl2 = -1;
                int cDt2 = -1, cF3 = -1, cD3 = -1, cA3 = -1, cCl3 = -1;
                int cF4 = -1, cD4 = -1, cA4 = -1, cCl4 = -1;

                for (int c = 0; c < cells.Count; c++)
                {
                    string rawCell = (cells[c] ?? "").Trim();
                    if (string.IsNullOrEmpty(rawCell)) continue;
                    string nh = NormHeader(rawCell);
                    if (string.IsNullOrEmpty(nh)) continue;
                    string nhNoSpace = nh.Replace(" ", "");

                    if (nh.Contains("TALEP NO") || nh.Contains("REF NO") || nh == "REF" || nhNoSpace == "REQUESTNO")
                        cRef = c;
                    else if (nh.Contains("ACENTE") || nh.Contains("AGENCY") || nh.Contains("AGT NAME") || nh.Contains("GRUP ADI") || nh == "SR NAME")
                        cAgt = c;
                    else if (nhNoSpace.Contains("MARKETSEMIROUTE") || nhNoSpace.Contains("SEMIROUTE") ||
                             nh == "PARKUR" || nh == "ROTA" || nh == "ROUTE" || nh == "HAT" || nh == "SECTOR")
                        cRoute = c;
                    else if (nh == "DEP 1" || nh == "DEP" || nh == "FROM" || nh == "ORIG" || nh == "KALKIS")
                        cD1 = c;
                    else if (nh == "ARR 1" || nh == "ARR" || nh == "TO" || nh == "DEST" || nh == "VARIS")
                        cA1 = c;
                    else if (nh == "FLIGHT NO 1" || nh == "FLIGHT NO" || nh == "SEFER NO" || nh == "SEFER" || nh == "UCUS NO")
                        cF1 = c;
                    else if (nh == "CLASS 1" || nh == "CLASS1" || nh == "SINIF 1")
                        cCl1 = c;
                    else if (nh == "DEP 2")
                        cD2 = c;
                    else if (nh == "ARR 2")
                        cA2 = c;
                    else if (nh == "FLIGHT NO 2")
                        cF2 = c;
                    else if (nh == "CLASS 2" || nh == "CLASS2" || nh == "SINIF 2")
                        cCl2 = c;
                    else if (nh == "DEP 3")
                        cD3 = c;
                    else if (nh == "ARR 3")
                        cA3 = c;
                    else if (nh == "FLIGHT NO 3")
                        cF3 = c;
                    else if (nh == "CLASS 3" || nh == "CLASS3" || nh == "SINIF 3")
                        cCl3 = c;
                    else if (nh == "DEP 4")
                        cD4 = c;
                    else if (nh == "ARR 4")
                        cA4 = c;
                    else if (nh == "FLIGHT NO 4")
                        cF4 = c;
                    else if (nh == "CLASS 4" || nh == "CLASS4" || nh == "SINIF 4")
                        cCl4 = c;
                    else if (nh == "PAX" || nh.Contains("YOLCU") || nh.Contains("ADULT") || nh.Contains("KISI") || nh.Contains("KOLTUK"))
                        cPax = c;
                    else if (nh == "DEP DATE 1" || nh == "DEP DATE" || nh == "TARIH" || nh == "UCUS TARIHI" ||
                             nh == "GIDIS TARIHI" || nh == "GIDIS TARIH" || nh == "DATE" || nhNoSpace == "FLIGHTYMD" || nhNoSpace == "FLIGHTDATE")
                        cDt1 = c;
                    else if (nh == "DEP DATE 2" || nh == "DONUS TARIHI" || nh == "DONUS TARIH" || nh == "RETURN DATE" || nh == "TARIH 2")
                        cDt2 = c;
                    else if (rawCell.IndexOf("Base+YR", StringComparison.OrdinalIgnoreCase) >= 0 || nh.Contains("BASE+YR") || nh.Contains("BASE YR") || nh == "UCRET" || nh == "TEKLIF")
                        cBaseYr = c;
                    else if (nh.Contains("GRUP PNR") || nh == "PNR")
                        cPnr = c;
                    else if (nh == "NOT" || nh == "NOTLAR" || nh == "NOTES" || nh == "ACIKLAMA")
                        cNotes = c;
                }

                if ((cRoute >= 0 || (cD1 >= 0 && cA1 >= 0)) && (cPax >= 0 || cDt1 >= 0 || cRef >= 0))
                {
                    headerIdx = r;
                    colRef = cRef;
                    colAgency = cAgt;
                    colPax = cPax;
                    colBaseYr = cBaseYr;
                    colPnr = cPnr;
                    colNotes = cNotes;
                    colRoute = cRoute;
                    colDate1 = cDt1; colFlt1 = cF1; colDep1 = cD1; colArr1 = cA1; colCls1 = cCl1;
                    colFlt2 = cF2; colDep2 = cD2; colArr2 = cA2; colCls2 = cCl2;
                    colDate2 = cDt2; colFlt3 = cF3; colDep3 = cD3; colArr3 = cA3; colCls3 = cCl3;
                    colFlt4 = cF4; colDep4 = cD4; colArr4 = cA4; colCls4 = cCl4;
                    break;
                }
            }

            int startIdx = headerIdx >= 0 ? headerIdx + 1 : 0;
            int seq = 0;
            int journeyCounter = 0;

            for (int r = startIdx; r < rows.Count; r++)
            {
                List<string> cells = rows[r].Value;
                if (cells == null || cells.Count == 0) continue;
                int excelRowNumber = rows[r].Key > 0 ? rows[r].Key : (r + 1);

                if (headerIdx >= 0)
                {
                    string agtStr = colAgency >= 0 ? GetCell(cells, colAgency) : "";
                    string refStr = colRef >= 0 ? GetCell(cells, colRef) : "";
                    string date1Str = colDate1 >= 0 ? GetCell(cells, colDate1) : "";
                    string date2Str = colDate2 >= 0 ? GetCell(cells, colDate2) : "";
                    int paxVal = 0;
                    if (colPax >= 0)
                        int.TryParse(Regex.Replace(GetCell(cells, colPax), @"[^\d]", ""), out paxVal);

                    string baseYrStr = colBaseYr >= 0 ? GetCell(cells, colBaseYr) : "";
                    string pnrStr = colPnr >= 0 ? GetCell(cells, colPnr) : "";
                    string noteStr = colNotes >= 0 ? GetCell(cells, colNotes) : "";

                    // Segment 1 (Gidiş 1)
                    string route1 = colRoute >= 0 ? GetCell(cells, colRoute) : "";
                    if (string.IsNullOrWhiteSpace(route1) && colDep1 >= 0 && colArr1 >= 0)
                    {
                        string d1 = GetCell(cells, colDep1);
                        string a1 = GetCell(cells, colArr1);
                        if (!string.IsNullOrWhiteSpace(d1) && !string.IsNullOrWhiteSpace(a1))
                            route1 = d1 + "-" + a1;
                    }
                    string flt1 = colFlt1 >= 0 ? GetCell(cells, colFlt1) : "";
                    string cls1 = colCls1 >= 0 ? GetCell(cells, colCls1) : "";

                    // Segment 2 (Gidiş 2 / Aktarma)
                    string route2 = "";
                    if (colDep2 >= 0 && colArr2 >= 0)
                    {
                        string d2 = GetCell(cells, colDep2);
                        string a2 = GetCell(cells, colArr2);
                        if (!string.IsNullOrWhiteSpace(d2) && !string.IsNullOrWhiteSpace(a2))
                            route2 = d2 + "-" + a2;
                    }
                    string flt2 = colFlt2 >= 0 ? GetCell(cells, colFlt2) : "";
                    string cls2 = colCls2 >= 0 ? GetCell(cells, colCls2) : "";

                    // Segment 3 (Dönüş 1)
                    string route3 = "";
                    if (colDep3 >= 0 && colArr3 >= 0)
                    {
                        string d3 = GetCell(cells, colDep3);
                        string a3 = GetCell(cells, colArr3);
                        if (!string.IsNullOrWhiteSpace(d3) && !string.IsNullOrWhiteSpace(a3))
                            route3 = d3 + "-" + a3;
                    }
                    string flt3 = colFlt3 >= 0 ? GetCell(cells, colFlt3) : "";
                    string cls3 = colCls3 >= 0 ? GetCell(cells, colCls3) : "";

                    // Segment 4 (Dönüş 2 / Aktarma)
                    string route4 = "";
                    if (colDep4 >= 0 && colArr4 >= 0)
                    {
                        string d4 = GetCell(cells, colDep4);
                        string a4 = GetCell(cells, colArr4);
                        if (!string.IsNullOrWhiteSpace(d4) && !string.IsNullOrWhiteSpace(a4))
                            route4 = d4 + "-" + a4;
                    }
                    string flt4 = colFlt4 >= 0 ? GetCell(cells, colFlt4) : "";
                    string cls4 = colCls4 >= 0 ? GetCell(cells, colCls4) : "";

                    // Eğer tek bir Parkur sütununda "CDGESB-ESBCDG" veya "MADESB-ESBGYD" gibi çoklu parkur yazılmışsa ayrıştır
                    List<string> multiRoutesInCol = (colRoute >= 0 && colDep1 < 0)
                        ? ExtractAllSemiRoutesFromText(route1)
                        : new List<string>();

                    string normRoute1 = multiRoutesInCol.Count >= 1 ? multiRoutesInCol[0] : NormalizeMarketSemiRoute(route1);
                    string normRoute2 = NormalizeMarketSemiRoute(route2);
                    string normRoute3 = NormalizeMarketSemiRoute(route3);
                    string normRoute4 = NormalizeMarketSemiRoute(route4);

                    if (multiRoutesInCol.Count == 2 && string.IsNullOrWhiteSpace(normRoute2) && string.IsNullOrWhiteSpace(normRoute3))
                    {
                        string o1, d1, o2, d2;
                        SplitSemiRoute(multiRoutesInCol[0], out o1, out d1);
                        SplitSemiRoute(multiRoutesInCol[1], out o2, out d2);
                        if (string.Equals(o1, d2, StringComparison.OrdinalIgnoreCase) && string.Equals(d1, o2, StringComparison.OrdinalIgnoreCase))
                        {
                            normRoute3 = multiRoutesInCol[1]; // Roundtrip dönüş bacağı (örn. CDGESB-ESBCDG)
                        }
                        else
                        {
                            normRoute2 = multiRoutesInCol[1]; // Aktarmalı devam bacağı (örn. MADESB-ESBGYD)
                        }
                    }
                    else if (multiRoutesInCol.Count >= 3 && string.IsNullOrWhiteSpace(normRoute2) && string.IsNullOrWhiteSpace(normRoute3))
                    {
                        normRoute2 = multiRoutesInCol[1];
                        normRoute3 = multiRoutesInCol[2];
                        if (multiRoutesInCol.Count >= 4 && string.IsNullOrWhiteSpace(normRoute4))
                            normRoute4 = multiRoutesInCol[3];
                    }

                    bool hasValidR1 = !string.IsNullOrWhiteSpace(normRoute1) && Regex.IsMatch(normRoute1, @"^[A-Z]{3}-[A-Z]{3}$");
                    bool hasValidR2 = !string.IsNullOrWhiteSpace(normRoute2) && Regex.IsMatch(normRoute2, @"^[A-Z]{3}-[A-Z]{3}$");
                    bool hasValidR3 = !string.IsNullOrWhiteSpace(normRoute3) && Regex.IsMatch(normRoute3, @"^[A-Z]{3}-[A-Z]{3}$");
                    bool hasValidR4 = !string.IsNullOrWhiteSpace(normRoute4) && Regex.IsMatch(normRoute4, @"^[A-Z]{3}-[A-Z]{3}$");

                    // Şablondaki boş satırları (sadece DOW=6 formülü olan satırları) atla
                    if (!hasValidR1 && !hasValidR2 && !hasValidR3 && !hasValidR4)
                        continue;

                    if (paxVal <= 0) paxVal = 30;

                    DateTime parsedDt1;
                    DateTime? dt1Null = null;
                    if (TryParseFlexibleDate(date1Str, out parsedDt1))
                        dt1Null = parsedDt1;

                    DateTime parsedDt2;
                    DateTime? dt2Null = null;
                    if (TryParseFlexibleDate(date2Str, out parsedDt2))
                        dt2Null = parsedDt2;

                    int y1, m1;
                    string ym1 = NormalizeFlightYm("", dt1Null, out y1, out m1);
                    int y2, m2;
                    string ym2 = NormalizeFlightYm("", dt2Null ?? dt1Null, out y2, out m2);

                    string baseRef = string.IsNullOrWhiteSpace(refStr) ? string.Format("REQ-{0:D3}", seq + 1) : refStr;
                    string safeAgt = string.IsNullOrWhiteSpace(agtStr) ? "Acente Talebi" : agtStr;

                    string fallbackReturnRoute = "";
                    if (!hasValidR3 && dt2Null.HasValue && hasValidR1 && colDep3 < 0)
                    {
                        string orig, dest;
                        SplitSemiRoute(normRoute1, out orig, out dest);
                        fallbackReturnRoute = (!string.IsNullOrEmpty(orig) && !string.IsNullOrEmpty(dest))
                            ? (dest + "-" + orig)
                            : normRoute1;
                    }

                    List<string> rowFullRoutes = new List<string>();
                    if (hasValidR1) rowFullRoutes.Add(normRoute1);
                    if (hasValidR2) rowFullRoutes.Add(normRoute2);
                    if (hasValidR3) rowFullRoutes.Add(normRoute3);
                    else if (!string.IsNullOrEmpty(fallbackReturnRoute)) rowFullRoutes.Add(fallbackReturnRoute);
                    if (hasValidR4) rowFullRoutes.Add(normRoute4);
                    string fullJourneyStr = string.Join(" ➔ ", rowFullRoutes.ToArray());

                    journeyCounter++;
                    int currentJourneyId = journeyCounter;

                    if (hasValidR1)
                    {
                        seq++;
                        list.Add(new AgencyFareRequestInput
                        {
                            RowNumber = seq,
                            SourceExcelRowIndex = excelRowNumber,
                            JourneyGroupId = currentJourneyId,
                            LegDirection = (hasValidR3 || !string.IsNullOrEmpty(fallbackReturnRoute) || hasValidR2) ? "Gidiş" : "Tek Yön",
                            FullJourneyRoutes = fullJourneyStr,
                            RefNo = baseRef,
                            AgencyName = safeAgt,
                            MarketSemiRoute = normRoute1,
                            FlightDateText = dt1Null.HasValue ? dt1Null.Value.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : date1Str,
                            ParsedFlightDate = dt1Null,
                            FlightYm = ym1,
                            RequestedPax = paxVal,
                            FlightNo = flt1,
                            Notes = BuildSegmentNote("Seg1 (Gidiş)", flt1, cls1, baseYrStr, pnrStr, noteStr)
                        });
                    }

                    if (hasValidR2)
                    {
                        seq++;
                        list.Add(new AgencyFareRequestInput
                        {
                            RowNumber = seq,
                            SourceExcelRowIndex = excelRowNumber,
                            JourneyGroupId = currentJourneyId,
                            LegDirection = "Gidiş Aktarma",
                            FullJourneyRoutes = fullJourneyStr,
                            RefNo = baseRef + " (Seg2)",
                            AgencyName = safeAgt,
                            MarketSemiRoute = normRoute2,
                            FlightDateText = dt1Null.HasValue ? dt1Null.Value.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : date1Str,
                            ParsedFlightDate = dt1Null,
                            FlightYm = ym1,
                            RequestedPax = paxVal,
                            FlightNo = flt2,
                            Notes = BuildSegmentNote("Seg2 (Gidiş Aktarma)", flt2, cls2, baseYrStr, pnrStr, noteStr)
                        });
                    }

                    if (hasValidR3)
                    {
                        DateTime? effDt3 = dt2Null ?? dt1Null;
                        seq++;
                        list.Add(new AgencyFareRequestInput
                        {
                            RowNumber = seq,
                            SourceExcelRowIndex = excelRowNumber,
                            JourneyGroupId = currentJourneyId,
                            LegDirection = "Dönüş",
                            FullJourneyRoutes = fullJourneyStr,
                            RefNo = baseRef + " (Dönüş)",
                            AgencyName = safeAgt,
                            MarketSemiRoute = normRoute3,
                            FlightDateText = effDt3.HasValue ? effDt3.Value.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : date2Str,
                            ParsedFlightDate = effDt3,
                            FlightYm = ym2,
                            RequestedPax = paxVal,
                            FlightNo = flt3,
                            Notes = BuildSegmentNote("Seg3 (Dönüş)", flt3, cls3, baseYrStr, pnrStr, noteStr)
                        });
                    }
                    else if (!string.IsNullOrEmpty(fallbackReturnRoute))
                    {
                        seq++;
                        list.Add(new AgencyFareRequestInput
                        {
                            RowNumber = seq,
                            SourceExcelRowIndex = excelRowNumber,
                            JourneyGroupId = currentJourneyId,
                            LegDirection = "Dönüş",
                            FullJourneyRoutes = fullJourneyStr,
                            RefNo = baseRef + " (Dönüş)",
                            AgencyName = safeAgt,
                            MarketSemiRoute = fallbackReturnRoute,
                            FlightDateText = dt2Null.Value.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture),
                            ParsedFlightDate = dt2Null,
                            FlightYm = ym2,
                            RequestedPax = paxVal,
                            FlightNo = "",
                            Notes = string.IsNullOrWhiteSpace(noteStr) ? "Dönüş Bacağı" : (noteStr + " (Dönüş)")
                        });
                    }

                    if (hasValidR4)
                    {
                        DateTime? effDt4 = dt2Null ?? dt1Null;
                        seq++;
                        list.Add(new AgencyFareRequestInput
                        {
                            RowNumber = seq,
                            SourceExcelRowIndex = excelRowNumber,
                            JourneyGroupId = currentJourneyId,
                            LegDirection = "Dönüş Aktarma",
                            FullJourneyRoutes = fullJourneyStr,
                            RefNo = baseRef + " (Dönüş-2)",
                            AgencyName = safeAgt,
                            MarketSemiRoute = normRoute4,
                            FlightDateText = effDt4.HasValue ? effDt4.Value.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : date2Str,
                            ParsedFlightDate = effDt4,
                            FlightYm = ym2,
                            RequestedPax = paxVal,
                            FlightNo = flt4,
                            Notes = BuildSegmentNote("Seg4 (Dönüş Aktarma)", flt4, cls4, baseYrStr, pnrStr, noteStr)
                        });
                    }
                }
                else
                {
                    // Başlıksız esnek satır tespiti: Hücrelerde parkur (CDG-ESB veya CDGESB-ESBCDG), tarih ve PAX sayısını otomatik bul
                    List<string> extractedRoutes = new List<string>();
                    string date1Str = "";
                    int paxVal = 0;
                    string agtStr = "";

                    foreach (string cell in cells)
                    {
                        string cTrim = (cell ?? "").Trim();
                        if (string.IsNullOrEmpty(cTrim)) continue;

                        if (extractedRoutes.Count == 0)
                        {
                            List<string> candRoutes = ExtractAllSemiRoutesFromText(cTrim);
                            if (candRoutes.Count > 0)
                            {
                                extractedRoutes = candRoutes;
                                continue;
                            }
                        }

                        DateTime tmpDt;
                        if (string.IsNullOrEmpty(date1Str) && TryParseFlexibleDate(cTrim, out tmpDt) && tmpDt.Year >= 2020 && tmpDt.Year <= 2035)
                        {
                            date1Str = tmpDt.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
                            continue;
                        }

                        int tmpPax;
                        if (paxVal <= 0 && int.TryParse(Regex.Replace(cTrim, @"[^\d]", ""), out tmpPax) && tmpPax >= 5 && tmpPax <= 500)
                        {
                            paxVal = tmpPax;
                            continue;
                        }

                        if (string.IsNullOrEmpty(agtStr) && cTrim.Length >= 3)
                        {
                            agtStr = cTrim;
                        }
                    }

                    if (extractedRoutes.Count == 0)
                        continue;

                    if (paxVal <= 0) paxVal = 30;
                    DateTime parsedDt1;
                    DateTime? dt1Null = null;
                    if (TryParseFlexibleDate(date1Str, out parsedDt1))
                        dt1Null = parsedDt1;

                    int y1, m1;
                    string ym1 = NormalizeFlightYm("", dt1Null, out y1, out m1);

                    journeyCounter++;
                    int currentJourneyId = journeyCounter;
                    string fullJourneyStr = string.Join(" ➔ ", extractedRoutes.ToArray());

                    for (int ri = 0; ri < extractedRoutes.Count; ri++)
                    {
                        seq++;
                        list.Add(new AgencyFareRequestInput
                        {
                            RowNumber = seq,
                            SourceExcelRowIndex = excelRowNumber,
                            JourneyGroupId = currentJourneyId,
                            LegDirection = extractedRoutes.Count == 1 ? "Tek Yön" : (ri == 0 ? "Gidiş" : "Dönüş"),
                            FullJourneyRoutes = fullJourneyStr,
                            RefNo = string.Format("REQ-{0:D3}", seq),
                            AgencyName = string.IsNullOrWhiteSpace(agtStr) ? "Acente Talebi" : agtStr,
                            MarketSemiRoute = extractedRoutes[ri],
                            FlightDateText = dt1Null.HasValue ? dt1Null.Value.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : date1Str,
                            ParsedFlightDate = dt1Null,
                            FlightYm = ym1,
                            RequestedPax = paxVal
                        });
                    }
                }
            }

            // Eğer Excel'de Gidiş (örn. CDG-ESB) ve Dönüş (örn. ESB-CDG) alt alta ayrı satırlarda verilmişse,
            // aynı acente ve aynı PAX sayısına sahip ardışık ters parkurları aynı JourneyGroupId altında Roundtrip olarak eşleştir
            PairConsecutiveRoundtripRequestRows(list);

            return list;
        }

        private static void PairConsecutiveRoundtripRequestRows(List<AgencyFareRequestInput> list)
        {
            if (list == null || list.Count < 2)
                return;

            // 1. Önce aynı Talep No (RefNo) ile ayrı satırlarda verilen bacakları tek yolculuk altında birleştir
            var refGroups = list
                .Where(x => x != null && !string.IsNullOrWhiteSpace(x.RefNo) && !x.RefNo.Trim().StartsWith("REQ-", StringComparison.OrdinalIgnoreCase))
                .GroupBy(x => x.RefNo.Trim(), StringComparer.OrdinalIgnoreCase)
                .Where(g => g.Count() >= 2)
                .ToList();

            foreach (var rg in refGroups)
            {
                List<AgencyFareRequestInput> rItems = rg.ToList();
                int sharedId = rItems[0].JourneyGroupId;
                string fullCombined = string.Join(" ➔ ", rItems.Select(x => x.MarketSemiRoute).ToArray());
                for (int ri = 0; ri < rItems.Count; ri++)
                {
                    rItems[ri].JourneyGroupId = sharedId;
                    rItems[ri].FullJourneyRoutes = fullCombined;
                    rItems[ri].LegDirection = ri == 0 ? "Gidiş" : (ri == rItems.Count - 1 ? "Dönüş" : "Aktarma");
                }
            }

            // 2. Sadece tek bacaklı (kendi JourneyGroupId'sinde tek başına olan) ardışık ters/aktarmalı satırları eşleştir
            Dictionary<int, int> groupCounts = new Dictionary<int, int>();
            foreach (AgencyFareRequestInput item in list)
            {
                if (item == null) continue;
                int c;
                groupCounts.TryGetValue(item.JourneyGroupId, out c);
                groupCounts[item.JourneyGroupId] = c + 1;
            }

            int i = 0;
            while (i < list.Count - 1)
            {
                AgencyFareRequestInput cur = list[i];
                AgencyFareRequestInput next = list[i + 1];
                int curCnt = 0, nextCnt = 0;
                if (cur != null) groupCounts.TryGetValue(cur.JourneyGroupId, out curCnt);
                if (next != null) groupCounts.TryGetValue(next.JourneyGroupId, out nextCnt);

                if (cur != null && next != null && curCnt == 1 && nextCnt == 1 &&
                    string.Equals(cur.AgencyName, next.AgencyName, StringComparison.OrdinalIgnoreCase) &&
                    cur.RequestedPax == next.RequestedPax)
                {
                    string o1, d1, o2, d2;
                    SplitSemiRoute(cur.MarketSemiRoute, out o1, out d1);
                    SplitSemiRoute(next.MarketSemiRoute, out o2, out d2);

                    bool isReverseRoundtrip = !string.IsNullOrEmpty(o1) && !string.IsNullOrEmpty(d1) &&
                                              string.Equals(o1, d2, StringComparison.OrdinalIgnoreCase) &&
                                              string.Equals(d1, o2, StringComparison.OrdinalIgnoreCase);

                    bool isConnectingLeg = !string.IsNullOrEmpty(o1) && !string.IsNullOrEmpty(d1) &&
                                           string.Equals(d1, o2, StringComparison.OrdinalIgnoreCase) &&
                                           !string.Equals(o1, d2, StringComparison.OrdinalIgnoreCase);

                    if (isReverseRoundtrip || isConnectingLeg)
                    {
                        next.JourneyGroupId = cur.JourneyGroupId;
                        cur.LegDirection = "Gidiş";
                        next.LegDirection = isReverseRoundtrip ? "Dönüş" : "Gidiş Aktarma";
                        string combined = cur.MarketSemiRoute + " ➔ " + next.MarketSemiRoute;
                        cur.FullJourneyRoutes = combined;
                        next.FullJourneyRoutes = combined;
                        i += 2;
                        continue;
                    }
                }
                i++;
            }
        }

        private static string BuildSegmentNote(string segLabel, string fltNo, string clsCode, string baseYr, string pnr, string extraNote)
        {
            List<string> parts = new List<string>();
            if (!string.IsNullOrWhiteSpace(segLabel)) parts.Add(segLabel);
            if (!string.IsNullOrWhiteSpace(fltNo)) parts.Add("Sefer: " + fltNo);
            if (!string.IsNullOrWhiteSpace(clsCode)) parts.Add("Sınıf: " + clsCode);
            if (!string.IsNullOrWhiteSpace(baseYr)) parts.Add("Base+YR: " + baseYr);
            if (!string.IsNullOrWhiteSpace(pnr)) parts.Add("PNR: " + pnr);
            if (!string.IsNullOrWhiteSpace(extraNote)) parts.Add(extraNote);
            return string.Join(" | ", parts.ToArray());
        }

        // =====================================================================
        // 4. GEÇEN SENE VERİLEN GRUP ÜCRETLERİ HAVUZU PARSER & ALL DATA ENTEGRASYONU
        // (Hem 'AJET GRUP TALEP LİSTESİ' 4-Segment Tablosunu, Hem SQL Raporu, Hem Düz Listeleri Okur)
        // =====================================================================
        public static List<PastGivenGroupFareRow> ParsePastGivenFaresFile(string filePath)
        {
            List<PastGivenGroupFareRow> result = new List<PastGivenGroupFareRow>();
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
                return result;

            List<KeyValuePair<int, List<string>>> rows = ReadAnyTabularRows(filePath);
            if (rows == null || rows.Count == 0)
                return result;

            int headerIdx = -1;
            int colReqNo = -1, colAgency = -1, colRoute = -1, colOrig = -1, colDest = -1;
            int colDate = -1, colYm = -1, colPax = -1, colUnitFare = -1, colTotalAmt = -1;
            int colCurr = -1, colClass = -1, colStatus = -1, colOfferDt = -1, colNotes = -1;

            // AJET GRUP TALEP LİSTESİ (4 Segmentli Grup Tablosu: DEP_1, ARR_1, CLASS_1..4, DEP_DATE_1..2, Base+YR, Talep No., Grup PNR) sütunları
            int colDepDate1 = -1, colFlt1 = -1, colDep1 = -1, colArr1 = -1, colCls1 = -1;
            int colFlt2 = -1, colDep2 = -1, colArr2 = -1, colCls2 = -1;
            int colDepDate2 = -1, colFlt3 = -1, colDep3 = -1, colArr3 = -1, colCls3 = -1;
            int colFlt4 = -1, colDep4 = -1, colArr4 = -1, colCls4 = -1;
            int colPnr = -1, colTimeLimit = -1;
            bool isMultiSegmentGroupTable = false;

            int maxScan = Math.Min(rows.Count, 200);
            for (int r = 0; r < maxScan; r++)
            {
                List<string> cells = rows[r].Value;
                if (cells == null || cells.Count == 0) continue;

                int cReq = -1, cAgt = -1, cRoute = -1, cOrig = -1, cDest = -1;
                int cDt = -1, cYm = -1, cPax = -1, cFare = -1, cTot = -1;
                int cCur = -1, cCls = -1, cSt = -1, cOff = -1, cNot = -1;

                int cDt1 = -1, cF1 = -1, cD1 = -1, cA1 = -1, cCl1 = -1;
                int cF2 = -1, cD2 = -1, cA2 = -1, cCl2 = -1;
                int cDt2 = -1, cF3 = -1, cD3 = -1, cA3 = -1, cCl3 = -1;
                int cF4 = -1, cD4 = -1, cA4 = -1, cCl4 = -1;
                int cPnr = -1, cTl = -1;

                for (int c = 0; c < cells.Count; c++)
                {
                    string rawCell = (cells[c] ?? "").Trim();
                    if (string.IsNullOrEmpty(rawCell)) continue;
                    string nh = NormHeader(rawCell);
                    if (string.IsNullOrEmpty(nh)) continue;
                    string nhNoSpace = nh.Replace(" ", "");

                    if (nhNoSpace == "REQUESTNO" || nh.Contains("TALEP NO") || nh.Contains("REF NO") || nh == "REF")
                        cReq = c;
                    else if (nhNoSpace == "SRNAME" || nh.Contains("AGT NAME") || nh.Contains("ACENTE") || nh.Contains("AGENCY") || nh.Contains("GRUP ADI") || nh.Contains("MUSTERI"))
                        cAgt = c;
                    else if (nhNoSpace.Contains("MARKETSEMIROUTE") || nhNoSpace.Contains("SEMIROUTE") ||
                             nh == "PARKUR" || nh == "ROTA" || nh == "ROUTE" || nh == "HAT" || nh.Contains("BIRLESIK PARKUR"))
                        cRoute = c;
                    else if (nh == "DEP 1")
                    {
                        cD1 = c;
                        if (cOrig < 0) cOrig = c;
                    }
                    else if (nh == "ARR 1")
                    {
                        cA1 = c;
                        if (cDest < 0) cDest = c;
                    }
                    else if (nhNoSpace == "FROMAIRPORT" || nh == "FROM" || nh == "ORIG" || nh == "DEP" || nh == "KALKIS")
                        cOrig = c;
                    else if (nhNoSpace == "TOAIRPORT" || nh == "TO" || nh == "DEST" || nh == "ARR" || nh == "VARIS")
                        cDest = c;
                    else if (nh == "DEP DATE 1")
                    {
                        cDt1 = c;
                        if (cDt < 0) cDt = c;
                    }
                    else if (nh == "DEP DATE 2")
                        cDt2 = c;
                    else if (nhNoSpace == "SCHDEPDT" || nhNoSpace == "FLIGHTYMD" || nhNoSpace == "FLIGHTDATE" ||
                             nh.Contains("UCUS TARIH") || nh == "TARIH" || nh == "DATE" || nh == "DEP DATE")
                        cDt = c;
                    else if (nhNoSpace == "FLIGHTYM" || nh == "YM" || nh == "AY")
                        cYm = c;
                    else if (nhNoSpace == "TOTALPAXCOUNT" || nhNoSpace == "ADULTCOUNT" || nh == "PAX" || nh.Contains("YOLCU"))
                        cPax = c;
                    else if (rawCell.IndexOf("Base+YR", StringComparison.OrdinalIgnoreCase) >= 0 ||
                             nh.Contains("BASE+YR") || nh.Contains("BASE YR") ||
                             nh.Contains("VERILEN UCRET") || nh.Contains("BIRIM UCRET") || nh.Contains("KISI BASI") ||
                             nhNoSpace == "UNITFARE" || nhNoSpace == "GROUPFARE" || nhNoSpace == "GIVENUNITFARE" ||
                             nhNoSpace == "UNITREV" || nh == "UCRET" || nh == "FARE" || nh == "TEKLIF")
                        cFare = c;
                    else if (nhNoSpace == "TOTALAMOUNT" || nh.Contains("TOPLAM TUTAR") || nh.Contains("TOTAL AMOUNT"))
                        cTot = c;
                    else if (nh == "CURRENCY" || nh == "CURR" || nh == "DOVIZ" || nh == "PARA BIRIMI")
                        cCur = c;
                    else if (nh == "CLASS 1" || nh == "CLASS1" || nh == "SINIF 1")
                    {
                        cCl1 = c;
                        if (cCls < 0) cCls = c;
                    }
                    else if (nh == "CLASS 2" || nh == "CLASS2" || nh == "SINIF 2")
                        cCl2 = c;
                    else if (nh == "CLASS 3" || nh == "CLASS3" || nh == "SINIF 3")
                        cCl3 = c;
                    else if (nh == "CLASS 4" || nh == "CLASS4" || nh == "SINIF 4")
                        cCl4 = c;
                    else if (nhNoSpace == "RESCLASS" || nh == "CLASS" || nh == "SINIF" || nh.Contains("FARE BASIS"))
                        cCls = c;
                    else if (nh == "FLIGHT NO 1")
                        cF1 = c;
                    else if (nh == "FLIGHT NO 2")
                        cF2 = c;
                    else if (nh == "FLIGHT NO 3")
                        cF3 = c;
                    else if (nh == "FLIGHT NO 4")
                        cF4 = c;
                    else if (nh == "DEP 2")
                        cD2 = c;
                    else if (nh == "ARR 2")
                        cA2 = c;
                    else if (nh == "DEP 3")
                        cD3 = c;
                    else if (nh == "ARR 3")
                        cA3 = c;
                    else if (nh == "DEP 4")
                        cD4 = c;
                    else if (nh == "ARR 4")
                        cA4 = c;
                    else if (nhNoSpace == "GROUPREQSTATUS" || nh == "STATUS" || nh == "STATU" || nh == "DURUM")
                        cSt = c;
                    else if (nhNoSpace == "GROUPOFFERDATE" || nh.Contains("TEKLIF TARIH"))
                        cOff = c;
                    else if (nh.Contains("GRUP PNR") || nh == "PNR")
                        cPnr = c;
                    else if (nh.Contains("TIME LIMIT") || nh.Contains("OPSIYON"))
                        cTl = c;
                    else if (nh == "NOT" || nh == "NOTLAR" || nh == "NOTES")
                        cNot = c;
                }

                bool hasMultiSegCols = (cD1 >= 0 && cA1 >= 0) && (cCl1 >= 0 || cFare >= 0 || cD2 >= 0 || cD3 >= 0);
                if (hasMultiSegCols || ((cRoute >= 0 || (cOrig >= 0 && cDest >= 0)) && (cFare >= 0 || cTot >= 0 || cCls >= 0)))
                {
                    headerIdx = r;
                    colReqNo = cReq;
                    colAgency = cAgt;
                    colRoute = cRoute;
                    colOrig = cOrig;
                    colDest = cDest;
                    colDate = cDt;
                    colYm = cYm;
                    colPax = cPax;
                    colUnitFare = cFare;
                    colTotalAmt = cTot;
                    colCurr = cCur;
                    colClass = cCls;
                    colStatus = cSt;
                    colOfferDt = cOff;
                    colNotes = cNot;

                    colDepDate1 = cDt1 >= 0 ? cDt1 : cDt;
                    colFlt1 = cF1; colDep1 = cD1 >= 0 ? cD1 : cOrig; colArr1 = cA1 >= 0 ? cA1 : cDest; colCls1 = cCl1 >= 0 ? cCl1 : cCls;
                    colFlt2 = cF2; colDep2 = cD2; colArr2 = cA2; colCls2 = cCl2;
                    colDepDate2 = cDt2; colFlt3 = cF3; colDep3 = cD3; colArr3 = cA3; colCls3 = cCl3;
                    colFlt4 = cF4; colDep4 = cD4; colArr4 = cA4; colCls4 = cCl4;
                    colPnr = cPnr;
                    colTimeLimit = cTl;
                    isMultiSegmentGroupTable = hasMultiSegCols;
                    break;
                }
            }

            int startRow = headerIdx >= 0 ? headerIdx + 1 : 0;
            if (headerIdx < 0)
            {
                // Başlıksız basit düzen: Acente | Parkur | Tarih | PAX | Verilen Ücret
                colAgency = 0;
                colRoute = 1;
                colDate = 2;
                colPax = 3;
                colUnitFare = 4;
            }

            List<RouteTaxUsdEntry> activeTaxes = RouteMileageAndTaxManager.LoadRouteTaxesUsd();

            for (int r = startRow; r < rows.Count; r++)
            {
                List<string> cells = rows[r].Value;
                if (cells == null || cells.Count == 0) continue;

                if (isMultiSegmentGroupTable)
                {
                    string reqNo = colReqNo >= 0 ? GetCell(cells, colReqNo) : "";
                    string agt = colAgency >= 0 ? GetCell(cells, colAgency) : "";
                    if (string.IsNullOrWhiteSpace(agt)) agt = "Acente";

                    int pax = 0;
                    if (colPax >= 0)
                        int.TryParse(Regex.Replace(GetCell(cells, colPax), @"[^\d]", ""), out pax);
                    if (pax <= 0) pax = 1;

                    string rawBaseYr = colUnitFare >= 0 ? GetCell(cells, colUnitFare) : "";
                    double baseYrFare;
                    string baseYrCur;
                    TryExtractFareFromClassOrText(rawBaseYr, out baseYrFare, out baseYrCur);

                    string pnr = colPnr >= 0 ? GetCell(cells, colPnr) : "";
                    string tl = colTimeLimit >= 0 ? GetCell(cells, colTimeLimit) : "";

                    string d1 = colDep1 >= 0 ? GetCell(cells, colDep1) : "";
                    string a1 = colArr1 >= 0 ? GetCell(cells, colArr1) : "";
                    string f1 = colFlt1 >= 0 ? GetCell(cells, colFlt1) : "";
                    string c1 = colCls1 >= 0 ? GetCell(cells, colCls1) : "";

                    string d2 = colDep2 >= 0 ? GetCell(cells, colDep2) : "";
                    string a2 = colArr2 >= 0 ? GetCell(cells, colArr2) : "";
                    string f2 = colFlt2 >= 0 ? GetCell(cells, colFlt2) : "";
                    string c2 = colCls2 >= 0 ? GetCell(cells, colCls2) : "";

                    string d3 = colDep3 >= 0 ? GetCell(cells, colDep3) : "";
                    string a3 = colArr3 >= 0 ? GetCell(cells, colArr3) : "";
                    string f3 = colFlt3 >= 0 ? GetCell(cells, colFlt3) : "";
                    string c3 = colCls3 >= 0 ? GetCell(cells, colCls3) : "";

                    string d4 = colDep4 >= 0 ? GetCell(cells, colDep4) : "";
                    string a4 = colArr4 >= 0 ? GetCell(cells, colArr4) : "";
                    string f4 = colFlt4 >= 0 ? GetCell(cells, colFlt4) : "";
                    string c4 = colCls4 >= 0 ? GetCell(cells, colCls4) : "";

                    string dt1Raw = colDepDate1 >= 0 ? GetCell(cells, colDepDate1) : "";
                    string dt2Raw = colDepDate2 >= 0 ? GetCell(cells, colDepDate2) : "";

                    string r1Norm = (!string.IsNullOrWhiteSpace(d1) && !string.IsNullOrWhiteSpace(a1)) ? NormalizeMarketSemiRoute(d1 + "-" + a1) : "";
                    string r2Norm = (!string.IsNullOrWhiteSpace(d2) && !string.IsNullOrWhiteSpace(a2)) ? NormalizeMarketSemiRoute(d2 + "-" + a2) : "";
                    string r3Norm = (!string.IsNullOrWhiteSpace(d3) && !string.IsNullOrWhiteSpace(a3)) ? NormalizeMarketSemiRoute(d3 + "-" + a3) : "";
                    string r4Norm = (!string.IsNullOrWhiteSpace(d4) && !string.IsNullOrWhiteSpace(a4)) ? NormalizeMarketSemiRoute(d4 + "-" + a4) : "";

                    List<string> activeRowRoutes = new List<string>();
                    if (!string.IsNullOrWhiteSpace(r1Norm) && Regex.IsMatch(r1Norm, @"^[A-Z]{3}-[A-Z]{3}$")) activeRowRoutes.Add(r1Norm);
                    if (!string.IsNullOrWhiteSpace(r2Norm) && Regex.IsMatch(r2Norm, @"^[A-Z]{3}-[A-Z]{3}$")) activeRowRoutes.Add(r2Norm);
                    if (!string.IsNullOrWhiteSpace(r3Norm) && Regex.IsMatch(r3Norm, @"^[A-Z]{3}-[A-Z]{3}$")) activeRowRoutes.Add(r3Norm);
                    if (!string.IsNullOrWhiteSpace(r4Norm) && Regex.IsMatch(r4Norm, @"^[A-Z]{3}-[A-Z]{3}$")) activeRowRoutes.Add(r4Norm);
                    if (activeRowRoutes.Count == 0) continue;

                    string fullRowItinerary = string.Join(" ➔ ", activeRowRoutes.ToArray());
                    int[] rowSegMiles;
                    int rowTotMiles;
                    double[] rowMileShares = RouteMileageAndTaxManager.CalculateMileageProrationShares(activeRowRoutes, out rowSegMiles, out rowTotMiles);

                    // Gidiş ve Dönüş yönlerindeki sınıf kodlarından (örn. 6MSTE390 -> 390) ücretleri çıkar
                    double fareCls1, fareCls2, fareCls3, fareCls4;
                    string cur1, cur2, cur3, cur4;
                    TryExtractFareFromClassOrText(c1, out fareCls1, out cur1);
                    TryExtractFareFromClassOrText(c2, out fareCls2, out cur2);
                    TryExtractFareFromClassOrText(c3, out fareCls3, out cur3);
                    TryExtractFareFromClassOrText(c4, out fareCls4, out cur4);

                    double outboundFallbackFare = fareCls1 > 0 ? fareCls1 : (fareCls2 > 0 ? fareCls2 : baseYrFare);
                    double inboundFallbackFare = fareCls3 > 0 ? fareCls3 : (fareCls4 > 0 ? fareCls4 : (baseYrFare > 0 ? baseYrFare : outboundFallbackFare));

                    double seg1Fare = fareCls1 > 0 ? fareCls1 : outboundFallbackFare;
                    double seg2Fare = fareCls2 > 0 ? fareCls2 : outboundFallbackFare;
                    double seg3Fare = fareCls3 > 0 ? fareCls3 : inboundFallbackFare;
                    double seg4Fare = fareCls4 > 0 ? fareCls4 : inboundFallbackFare;

                    // Madde 5: Eğer yurtdışı bir noktadan çıkıp başka bir yurtdışı noktasına gidiyorsa (örn. MAD-ESB + ESB-GYD)
                    // ve her iki segmentte ayrı ayrı ücret tanımlanmamışsa (veya tek bir toplam ücret verilmişse) mil oranı kadar ücreti paylaştır
                    if (!string.IsNullOrWhiteSpace(r1Norm) && !string.IsNullOrWhiteSpace(r2Norm))
                    {
                        bool r1Dom = IsPureTurkishDomesticRoute(r1Norm);
                        bool r2Dom = IsPureTurkishDomesticRoute(r2Norm);
                        if (!r1Dom && !r2Dom && (fareCls2 <= 0 || Math.Abs(fareCls1 - fareCls2) < 0.01) && outboundFallbackFare > 0)
                        {
                            int[] outMiles;
                            int outTotMiles;
                            double[] outShares = RouteMileageAndTaxManager.CalculateMileageProrationShares(new List<string> { r1Norm, r2Norm }, out outMiles, out outTotMiles);
                            seg1Fare = Math.Round(outboundFallbackFare * outShares[0], 2);
                            seg2Fare = Math.Round(outboundFallbackFare * outShares[1], 2);
                        }
                    }

                    if (!string.IsNullOrWhiteSpace(r3Norm) && !string.IsNullOrWhiteSpace(r4Norm))
                    {
                        bool r3Dom = IsPureTurkishDomesticRoute(r3Norm);
                        bool r4Dom = IsPureTurkishDomesticRoute(r4Norm);
                        if (!r3Dom && !r4Dom && (fareCls4 <= 0 || Math.Abs(fareCls3 - fareCls4) < 0.01) && inboundFallbackFare > 0)
                        {
                            int[] inMiles;
                            int inTotMiles;
                            double[] inShares = RouteMileageAndTaxManager.CalculateMileageProrationShares(new List<string> { r3Norm, r4Norm }, out inMiles, out inTotMiles);
                            seg3Fare = Math.Round(inboundFallbackFare * inShares[0], 2);
                            seg4Fare = Math.Round(inboundFallbackFare * inShares[1], 2);
                        }
                    }

                    AddMultiSegGivenFareRow(result, reqNo, agt, d1, a1, dt1Raw, pax, seg1Fare, baseYrCur, c1, f1, pnr, tl, "Seg1 (Gidiş)", fullRowItinerary, activeRowRoutes.Count, rowTotMiles, activeTaxes);
                    AddMultiSegGivenFareRow(result, reqNo, agt, d2, a2, dt1Raw, pax, seg2Fare, baseYrCur, c2, f2, pnr, tl, "Seg2 (Gidiş Aktarma)", fullRowItinerary, activeRowRoutes.Count, rowTotMiles, activeTaxes);
                    AddMultiSegGivenFareRow(result, reqNo, agt, d3, a3, !string.IsNullOrWhiteSpace(dt2Raw) ? dt2Raw : dt1Raw, pax, seg3Fare, baseYrCur, c3, f3, pnr, tl, "Seg3 (Dönüş)", fullRowItinerary, activeRowRoutes.Count, rowTotMiles, activeTaxes);
                    AddMultiSegGivenFareRow(result, reqNo, agt, d4, a4, !string.IsNullOrWhiteSpace(dt2Raw) ? dt2Raw : dt1Raw, pax, seg4Fare, baseYrCur, c4, f4, pnr, tl, "Seg4 (Dönüş Aktarma)", fullRowItinerary, activeRowRoutes.Count, rowTotMiles, activeTaxes);
                    continue;
                }

                string rawRoute = colRoute >= 0 ? GetCell(cells, colRoute) : "";
                if (string.IsNullOrWhiteSpace(rawRoute) && colOrig >= 0 && colDest >= 0)
                {
                    string o = GetCell(cells, colOrig);
                    string d = GetCell(cells, colDest);
                    if (!string.IsNullOrWhiteSpace(o) && !string.IsNullOrWhiteSpace(d))
                        rawRoute = o + "-" + d;
                }

                List<string> parsedRouteList = ExtractAllSemiRoutesFromText(rawRoute);
                if (parsedRouteList.Count == 0) continue;

                int paxStd = 0;
                if (colPax >= 0)
                    int.TryParse(Regex.Replace(GetCell(cells, colPax), @"[^\d]", ""), out paxStd);
                if (paxStd <= 0) paxStd = 1;

                double unitFare = colUnitFare >= 0 ? ParseFlexibleDouble(GetCell(cells, colUnitFare)) : 0.0;
                double totalAmt = colTotalAmt >= 0 ? ParseFlexibleDouble(GetCell(cells, colTotalAmt)) : 0.0;
                string cls = colClass >= 0 ? GetCell(cells, colClass) : "";

                if (unitFare <= 0.0 && !string.IsNullOrWhiteSpace(cls))
                {
                    double clsFare;
                    string clsCur;
                    if (TryExtractFareFromClassOrText(cls, out clsFare, out clsCur))
                        unitFare = clsFare;
                }

                // Çok segmentli satırlarda ("MADESB-ESBGYD" veya "MAD-ESB / ESB-GYD") mil oranına göre prorasyon yap
                int[] segMilesArr;
                int totJourneyMiles;
                double[] mileShares = RouteMileageAndTaxManager.CalculateMileageProrationShares(parsedRouteList, out segMilesArr, out totJourneyMiles);
                string fullRoutesStr = string.Join(" ➔ ", parsedRouteList.ToArray());

                double journeyPerPaxFare = 0.0;
                bool prorateAcrossSegments = false;
                if (parsedRouteList.Count > 1)
                {
                    if (totalAmt > 0.0 && unitFare <= 0.0)
                    {
                        journeyPerPaxFare = totalAmt / paxStd;
                        prorateAcrossSegments = true;
                    }
                    else if (unitFare > 0.0)
                    {
                        journeyPerPaxFare = unitFare;
                        prorateAcrossSegments = true;
                    }
                }
                else if (unitFare <= 0.0 && totalAmt > 0.0)
                {
                    unitFare = Math.Round(totalAmt / paxStd, 2);
                }

                if (unitFare <= 0.0 && journeyPerPaxFare <= 0.0)
                    continue;

                string rawDate = colDate >= 0 ? GetCell(cells, colDate) : "";
                DateTime parsedDt;
                DateTime? dtNull = null;
                if (TryParseFlexibleDate(rawDate, out parsedDt))
                    dtNull = parsedDt;

                int ymY, ymM;
                string normYm = NormalizeFlightYm(colYm >= 0 ? GetCell(cells, colYm) : "", dtNull, out ymY, out ymM);

                string agtStd = colAgency >= 0 ? GetCell(cells, colAgency) : "Bilinmeyen Acente";
                if (string.IsNullOrWhiteSpace(agtStd)) agtStd = "Acente";

                string reqNoStd = colReqNo >= 0 ? GetCell(cells, colReqNo) : "";
                string cur = colCurr >= 0 ? GetCell(cells, colCurr).ToUpperInvariant() : "USD";
                if (string.IsNullOrWhiteSpace(cur)) cur = "USD";

                string st = colStatus >= 0 ? GetCell(cells, colStatus) : "";
                string offDt = colOfferDt >= 0 ? GetCell(cells, colOfferDt) : "";
                string notes = colNotes >= 0 ? GetCell(cells, colNotes) : "";
                string grpCat = RouteMileageAndTaxManager.ClassifyGroupCategoryByClass(cls);

                for (int idx = 0; idx < parsedRouteList.Count; idx++)
                {
                    string normR = parsedRouteList[idx];
                    double legGrossFare = prorateAcrossSegments
                        ? Math.Round(journeyPerPaxFare * mileShares[idx], 2)
                        : Math.Round(unitFare, 2);

                    double taxUsd = RouteMileageAndTaxManager.GetTaxUsdForRoute(normR, activeTaxes);
                    double netBaseYr = Math.Max(0.0, Math.Round(legGrossFare - taxUsd, 2));

                    result.Add(new PastGivenGroupFareRow
                    {
                        RequestNo = reqNoStd,
                        AgencyName = agtStd,
                        MarketSemiRoute = normR,
                        FullRequestRoutes = fullRoutesStr,
                        SegmentCount = parsedRouteList.Count,
                        FlightDateText = dtNull.HasValue ? dtNull.Value.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : rawDate,
                        ParsedFlightDate = dtNull,
                        FlightYm = normYm,
                        Year = dtNull.HasValue ? dtNull.Value.Year : ymY,
                        Month = dtNull.HasValue ? dtNull.Value.Month : ymM,
                        Day = dtNull.HasValue ? dtNull.Value.Day : 0,
                        PaxCount = paxStd,
                        GivenUnitFare = legGrossFare,
                        GrossTotalUnitFare = legGrossFare,
                        TaxUsd = Math.Round(taxUsd, 2),
                        NetBaseYrUnitFare = netBaseYr,
                        TotalAmount = totalAmt > 0 ? Math.Round(totalAmt, 2) : Math.Round(legGrossFare * paxStd, 2),
                        Currency = cur,
                        ResClass = cls,
                        GroupCategory = grpCat,
                        RouteMiles = segMilesArr[idx],
                        TotalJourneyMiles = totJourneyMiles,
                        MileageSharePct = Math.Round(mileShares[idx] * 100.0, 2),
                        Status = st,
                        OfferDateText = offDt,
                        Notes = notes
                    });
                }
            }

            EnrichAndProratePoolFares(result, activeTaxes);
            return result;
        }

        private static bool IsPureTurkishDomesticRoute(string semiRoute)
        {
            string orig, dest;
            SplitSemiRoute(semiRoute, out orig, out dest);
            if (string.IsNullOrEmpty(orig) || string.IsNullOrEmpty(dest))
                return false;
            return RouteMileageAndTaxManager.IsTurkishAirport(orig) &&
                   RouteMileageAndTaxManager.IsTurkishAirport(dest) &&
                   !string.Equals(orig, "ECN", StringComparison.OrdinalIgnoreCase) &&
                   !string.Equals(dest, "ECN", StringComparison.OrdinalIgnoreCase);
        }

        private static void AddMultiSegGivenFareRow(
            List<PastGivenGroupFareRow> target,
            string reqNo,
            string agencyName,
            string depAirport,
            string arrAirport,
            string rawDate,
            int pax,
            double unitFare,
            string detectedCurr,
            string resClass,
            string flightNo,
            string pnr,
            string timeLimit,
            string segTag,
            string fullRowItinerary,
            int totalSegCount,
            int totalJourneyMiles,
            List<RouteTaxUsdEntry> activeTaxes)
        {
            if (string.IsNullOrWhiteSpace(depAirport) || string.IsNullOrWhiteSpace(arrAirport) || unitFare <= 0.0)
                return;

            string normR = NormalizeMarketSemiRoute(depAirport + "-" + arrAirport);
            if (string.IsNullOrWhiteSpace(normR) || !Regex.IsMatch(normR, @"^[A-Z]{3}-[A-Z]{3}$"))
                return;

            DateTime parsedDt;
            DateTime? dtNull = null;
            if (TryParseFlexibleDate(rawDate, out parsedDt))
                dtNull = parsedDt;

            int ymY, ymM;
            string normYm = NormalizeFlightYm("", dtNull, out ymY, out ymM);

            List<string> noteParts = new List<string>();
            if (!string.IsNullOrWhiteSpace(segTag)) noteParts.Add(segTag);
            if (!string.IsNullOrWhiteSpace(flightNo)) noteParts.Add("Sefer: " + flightNo);
            if (!string.IsNullOrWhiteSpace(pnr)) noteParts.Add("PNR: " + pnr);

            string tlFormatted = timeLimit ?? "";
            DateTime tlDt;
            if (!string.IsNullOrWhiteSpace(tlFormatted) && TryParseFlexibleDate(tlFormatted, out tlDt))
                tlFormatted = tlDt.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);

            int routeMiles = RouteMileageAndTaxManager.GetRouteMiles(normR);
            int effTotMiles = totalJourneyMiles > 0 ? totalJourneyMiles : routeMiles;
            double sharePct = effTotMiles > 0 ? Math.Round((routeMiles * 100.0) / effTotMiles, 2) : 100.0;
            double taxUsd = RouteMileageAndTaxManager.GetTaxUsdForRoute(normR, activeTaxes);
            double grossFare = Math.Round(unitFare, 2);
            double netBaseYr = Math.Max(0.0, Math.Round(grossFare - taxUsd, 2));

            target.Add(new PastGivenGroupFareRow
            {
                RequestNo = reqNo ?? "",
                AgencyName = agencyName ?? "Acente",
                MarketSemiRoute = normR,
                FullRequestRoutes = !string.IsNullOrWhiteSpace(fullRowItinerary) ? fullRowItinerary : normR,
                SegmentCount = Math.Max(1, totalSegCount),
                FlightDateText = dtNull.HasValue ? dtNull.Value.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : (rawDate ?? ""),
                ParsedFlightDate = dtNull,
                FlightYm = normYm,
                Year = dtNull.HasValue ? dtNull.Value.Year : ymY,
                Month = dtNull.HasValue ? dtNull.Value.Month : ymM,
                Day = dtNull.HasValue ? dtNull.Value.Day : 0,
                PaxCount = pax > 0 ? pax : 1,
                GivenUnitFare = grossFare,
                GrossTotalUnitFare = grossFare,
                TaxUsd = Math.Round(taxUsd, 2),
                NetBaseYrUnitFare = netBaseYr,
                TotalAmount = Math.Round(grossFare * (pax > 0 ? pax : 1), 2),
                Currency = !string.IsNullOrWhiteSpace(detectedCurr) ? detectedCurr : "USD",
                ResClass = resClass ?? "",
                GroupCategory = RouteMileageAndTaxManager.ClassifyGroupCategoryByClass(resClass),
                RouteMiles = routeMiles,
                TotalJourneyMiles = effTotMiles,
                MileageSharePct = sharePct,
                Status = !string.IsNullOrWhiteSpace(pnr) ? "PNR:" + pnr : "OK",
                OfferDateText = tlFormatted,
                Notes = string.Join(" | ", noteParts.ToArray())
            });
        }

        /// <summary>
        /// Programdaki mevcut All Data ana veri havuzundan (master_all_data.tsv) ücret teklifi verilmiş (TotalAmount > 0)
        /// tüm geçmiş ve ileri tarihli talepleri çekerek;
        /// - Talebin içindeki TÜM parkurları (FullRequestRoutes: örn. "MAD-ESB ➔ ESB-GYD" veya "VKO-ESB ➔ ESB-VKO"),
        /// - Sınıfına göre ("6"=Seri, "G"=Hac/Umre, Diğer=Münferit) grup kategorisini,
        /// - AirmilesCalculator.com mil oranına göre prorasyonlu bacak ücretini (GrossTotalUnitFare) ve
        /// - USD vergi düşülmüş net ücreti (Base+YR = NetBaseYrUnitFare)
        /// hesaplayıp Geçmiş Verilen Grup Ücretleri listesine dönüştürür.
        /// </summary>
        public static List<PastGivenGroupFareRow> ExtractPastGivenFaresFromAllDataPool(AppConfig cfg, string customMasterTsvPath = null)
        {
            List<PastGivenGroupFareRow> extracted = new List<PastGivenGroupFareRow>();
            List<MasterAllDataSegmentRow> allSegments = LoadPricedMasterPoolSegmentRows(cfg, customMasterTsvPath);
            if (allSegments == null || allSegments.Count == 0)
                return extracted;

            List<RouteTaxUsdEntry> activeTaxes = RouteMileageAndTaxManager.LoadRouteTaxesUsd();

            var byReq = allSegments
                .Where(s => s != null && !string.IsNullOrWhiteSpace(s.RequestNo) && s.TotalAmount > 0)
                .GroupBy(s => s.RequestNo.Trim(), StringComparer.OrdinalIgnoreCase);

            foreach (var grp in byReq)
            {
                List<MasterAllDataSegmentRow> rawSegs = grp.ToList();
                List<MasterAllDataSegmentRow> validSegs = new List<MasterAllDataSegmentRow>();
                List<string> segRoutes = new List<string>();

                foreach (MasterAllDataSegmentRow s in rawSegs)
                {
                    string r = NormalizeMarketSemiRoute((s.FromAirport ?? "") + "-" + (s.ToAirport ?? ""));
                    if (!string.IsNullOrWhiteSpace(r) && r.Length == 7 && r[3] == '-')
                    {
                        validSegs.Add(s);
                        segRoutes.Add(r);
                    }
                }

                if (validSegs.Count == 0)
                    continue;

                int segCount = validSegs.Count;
                MasterAllDataSegmentRow first = validSegs[0];
                int pax = first.TotalPaxCount > 0 ? first.TotalPaxCount : (first.AdultCount > 0 ? first.AdultCount : 1);
                double totalAmt = first.TotalAmount;
                double totalJourneyPerPaxFare = totalAmt / pax;
                if (totalJourneyPerPaxFare <= 0.0)
                    continue;

                // Madde 4 & Madde 5: Tüm parkurları birleştir ve AirmilesCalculator.com mil oranlarına göre prorasyon yap
                string fullRequestRoutes = string.Join(" ➔ ", segRoutes.ToArray());
                int[] segMilesArr;
                int totalJourneyMiles;
                double[] mileShares = RouteMileageAndTaxManager.CalculateMileageProrationShares(segRoutes, out segMilesArr, out totalJourneyMiles);

                // Eğer talebin herhangi bir segmentinde 6 (Seri) veya G (Hac/Umre) varsa tüm talebin kategorisini tutarlı belirle
                string requestLevelClass = "";
                foreach (MasterAllDataSegmentRow s in validSegs)
                {
                    if (!string.IsNullOrWhiteSpace(s.ResClass))
                    {
                        string cTrim = s.ResClass.Trim().ToUpperInvariant();
                        if (cTrim.StartsWith("6") || cTrim.StartsWith("G"))
                        {
                            requestLevelClass = s.ResClass.Trim();
                            break;
                        }
                        if (string.IsNullOrEmpty(requestLevelClass))
                            requestLevelClass = s.ResClass.Trim();
                    }
                }

                for (int i = 0; i < validSegs.Count; i++)
                {
                    MasterAllDataSegmentRow seg = validSegs[i];
                    string route = segRoutes[i];
                    double share = mileShares[i];
                    double proratedGrossUnitFare = Math.Round(totalJourneyPerPaxFare * share, 2);
                    if (proratedGrossUnitFare <= 0.0)
                        continue;

                    DateTime parsedDep;
                    DateTime? dtNull = null;
                    if (TryParseFlexibleDate(seg.SchDepDt, out parsedDep))
                        dtNull = parsedDep;

                    int ymY, ymM;
                    string normYm = NormalizeFlightYm("", dtNull, out ymY, out ymM);

                    string effectiveClass = !string.IsNullOrWhiteSpace(seg.ResClass) ? seg.ResClass.Trim() : requestLevelClass;
                    string grpCategory = RouteMileageAndTaxManager.ClassifyGroupCategoryByClass(
                        !string.IsNullOrWhiteSpace(requestLevelClass) ? requestLevelClass : effectiveClass);

                    double taxUsd = RouteMileageAndTaxManager.GetTaxUsdForRoute(route, activeTaxes);
                    double netBaseYr = Math.Max(0.0, Math.Round(proratedGrossUnitFare - taxUsd, 2));

                    extracted.Add(new PastGivenGroupFareRow
                    {
                        RequestNo = seg.RequestNo ?? "",
                        AgencyName = !string.IsNullOrWhiteSpace(seg.SrName) ? seg.SrName.Trim() : "Acente",
                        MarketSemiRoute = route,
                        FullRequestRoutes = fullRequestRoutes,
                        SegmentCount = segCount,
                        FlightDateText = dtNull.HasValue ? dtNull.Value.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : (seg.SchDepDt ?? ""),
                        ParsedFlightDate = dtNull,
                        FlightYm = normYm,
                        Year = dtNull.HasValue ? dtNull.Value.Year : ymY,
                        Month = dtNull.HasValue ? dtNull.Value.Month : ymM,
                        Day = dtNull.HasValue ? dtNull.Value.Day : 0,
                        PaxCount = pax,
                        GivenUnitFare = proratedGrossUnitFare,
                        GrossTotalUnitFare = proratedGrossUnitFare,
                        TaxUsd = Math.Round(taxUsd, 2),
                        NetBaseYrUnitFare = netBaseYr,
                        TotalAmount = totalAmt,
                        Currency = !string.IsNullOrWhiteSpace(seg.Currency) ? seg.Currency.Trim().ToUpperInvariant() : "USD",
                        ResClass = effectiveClass,
                        GroupCategory = grpCategory,
                        RouteMiles = segMilesArr[i],
                        TotalJourneyMiles = totalJourneyMiles,
                        MileageSharePct = Math.Round(share * 100.0, 2),
                        Status = seg.GroupReqStatus ?? "",
                        OfferDateText = seg.GroupOfferDate ?? "",
                        Notes = segCount > 1
                            ? string.Format(CultureInfo.InvariantCulture, "{0} Segment ({1}) | Mil Payı: %{2:0.#}", segCount, fullRequestRoutes, share * 100.0)
                            : "Tek Yön"
                    });
                }
            }

            return extracted;
        }

        /// <summary>
        /// Havuzdaki tüm grup ücreti kayıtlarının:
        /// 1) Aynı RequestNo altındaki tüm parkurlarını (FullRequestRoutes),
        /// 2) Mil bazlı prorasyon paylarını (MileageSharePct, GrossTotalUnitFare),
        /// 3) Sınıfına göre Seri ("6") / Hac-Umre ("G") / Münferit ayrımını (GroupCategory),
        /// 4) Yüklenen USD vergi tablosuna göre Vergi (TaxUsd) ve Vergisiz Net Ücretini (NetBaseYrUnitFare = Base+YR)
        /// günceller.
        /// </summary>
        public static void EnrichAndProratePoolFares(List<PastGivenGroupFareRow> rows, List<RouteTaxUsdEntry> taxEntries = null)
        {
            if (rows == null || rows.Count == 0)
                return;

            List<RouteTaxUsdEntry> activeTaxes = taxEntries ?? RouteMileageAndTaxManager.LoadRouteTaxesUsd();

            // 1. RequestNo bazında gruplayarak FullRequestRoutes henüz dolmamış veya eski eşit bölünmüş kayıtları mil oranıyla güncelle
            var byReq = rows
                .Where(x => x != null && !string.IsNullOrWhiteSpace(x.RequestNo))
                .GroupBy(x => x.RequestNo.Trim(), StringComparer.OrdinalIgnoreCase);

            foreach (var grp in byReq)
            {
                List<PastGivenGroupFareRow> reqRows = grp.ToList();
                List<string> segRoutes = reqRows.Select(x => NormalizeMarketSemiRoute(x.MarketSemiRoute)).ToList();
                string joinedRoutes = string.Join(" ➔ ", segRoutes.ToArray());

                int[] segMiles;
                int totMiles;
                double[] shares = RouteMileageAndTaxManager.CalculateMileageProrationShares(segRoutes, out segMiles, out totMiles);

                // Eğer bu grup All Data'dan gelmişse (Notes içinde "Segmentli Talep" veya TotalAmount tüm talebin toplamıysa)
                bool isAllDataMultiSeg = reqRows.Count > 1 &&
                                         !reqRows.Any(x => x.IsManualReference || x.IsFareNetBaseYr) &&
                                         reqRows.All(x => x.TotalAmount > 0 && Math.Abs(x.TotalAmount - reqRows[0].TotalAmount) < 0.05) &&
                                         !reqRows.Any(x => (x.Notes ?? "").Contains("Seg1"));

                string groupCat = "Münferit";
                foreach (PastGivenGroupFareRow item in reqRows)
                {
                    string cat = RouteMileageAndTaxManager.ClassifyGroupCategoryByClass(item.ResClass);
                    if (cat == "Seri" || cat == "Hac/Umre")
                    {
                        groupCat = cat;
                        break;
                    }
                }

                for (int i = 0; i < reqRows.Count; i++)
                {
                    PastGivenGroupFareRow item = reqRows[i];
                    if (string.IsNullOrWhiteSpace(item.FullRequestRoutes) || item.FullRequestRoutes == item.MarketSemiRoute)
                        item.FullRequestRoutes = joinedRoutes;

                    item.SegmentCount = Math.Max(item.SegmentCount, reqRows.Count);
                    item.RouteMiles = segMiles[i];
                    item.TotalJourneyMiles = totMiles;
                    item.MileageSharePct = Math.Round(shares[i] * 100.0, 2);
                    if (!item.IsManualReference || !string.IsNullOrWhiteSpace(item.ResClass))
                    {
                        item.GroupCategory = !string.IsNullOrWhiteSpace(item.ResClass)
                            ? RouteMileageAndTaxManager.ClassifyGroupCategoryByClass(item.ResClass)
                            : groupCat;
                        if (item.GroupCategory == "Münferit" && groupCat != "Münferit")
                            item.GroupCategory = groupCat;
                    }

                    if (isAllDataMultiSeg && item.PaxCount > 0 && item.TotalAmount > 0)
                    {
                        double totalJourneyPerPax = item.TotalAmount / item.PaxCount;
                        double prorated = Math.Round(totalJourneyPerPax * shares[i], 2);
                        if (prorated > 0)
                        {
                            item.GivenUnitFare = prorated;
                            item.GrossTotalUnitFare = prorated;
                        }
                    }
                }
            }

            // 2. Tüm satırlar için Yıl, Kategori, Mil, Vergi (USD), Base+YR ve Statü (PC, OD, GO, OC vb.) alanlarını kesinleştir
            Dictionary<string, string> masterStatusByReqNo = LoadMasterPoolStatusMapFast();
            foreach (PastGivenGroupFareRow r in rows)
            {
                if (r == null) continue;
                if (!r.IsManualReference && !string.IsNullOrWhiteSpace(r.RequestNo) &&
                    (string.IsNullOrWhiteSpace(r.Status) || r.Status == "-" || r.Status == "OK" || r.Status.StartsWith("PNR:", StringComparison.OrdinalIgnoreCase)))
                {
                    string mappedSt;
                    if (masterStatusByReqNo.TryGetValue(r.RequestNo.Trim(), out mappedSt) && !string.IsNullOrWhiteSpace(mappedSt))
                    {
                        r.Status = mappedSt;
                    }
                }
                if (!string.IsNullOrWhiteSpace(r.Status))
                    r.Status = r.Status.Trim().ToUpperInvariant();

                r.MarketSemiRoute = NormalizeMarketSemiRoute(r.MarketSemiRoute);
                if (string.IsNullOrWhiteSpace(r.FullRequestRoutes))
                    r.FullRequestRoutes = r.MarketSemiRoute;
                if (r.SegmentCount <= 0)
                    r.SegmentCount = 1;

                if (!r.ParsedFlightDate.HasValue && !string.IsNullOrWhiteSpace(r.FlightDateText))
                {
                    DateTime dt;
                    if (TryParseFlexibleDate(r.FlightDateText, out dt))
                        r.ParsedFlightDate = dt;
                }
                if (r.Year <= 0)
                {
                    if (r.ParsedFlightDate.HasValue)
                        r.Year = r.ParsedFlightDate.Value.Year;
                    else if (!string.IsNullOrWhiteSpace(r.FlightYm) && r.FlightYm.Length >= 4)
                    {
                        int y;
                        if (int.TryParse(r.FlightYm.Substring(0, 4), out y))
                            r.Year = y;
                    }
                }
                if (r.Month <= 0 && r.ParsedFlightDate.HasValue)
                    r.Month = r.ParsedFlightDate.Value.Month;
                if (r.Day <= 0 && r.ParsedFlightDate.HasValue)
                    r.Day = r.ParsedFlightDate.Value.Day;

                if (!r.IsManualReference || string.IsNullOrWhiteSpace(r.GroupCategory))
                {
                    if (!string.IsNullOrWhiteSpace(r.ResClass) || string.IsNullOrWhiteSpace(r.GroupCategory))
                        r.GroupCategory = RouteMileageAndTaxManager.ClassifyGroupCategoryByClass(r.ResClass);
                }
                if (r.RouteMiles <= 0)
                    r.RouteMiles = RouteMileageAndTaxManager.GetRouteMiles(r.MarketSemiRoute);
                if (r.TotalJourneyMiles <= 0)
                    r.TotalJourneyMiles = r.RouteMiles;
                if (r.MileageSharePct <= 0.0)
                    r.MileageSharePct = 100.0;

                double taxUsd = RouteMileageAndTaxManager.GetTaxUsdForRoute(r.MarketSemiRoute, activeTaxes);
                r.TaxUsd = Math.Round(taxUsd, 2);

                if (r.IsFareNetBaseYr && r.NetBaseYrUnitFare > 0.0)
                {
                    r.GrossTotalUnitFare = Math.Round(r.NetBaseYrUnitFare + r.TaxUsd, 2);
                    r.GivenUnitFare = r.GrossTotalUnitFare;
                }
                else
                {
                    if (r.GrossTotalUnitFare <= 0.0)
                        r.GrossTotalUnitFare = r.GivenUnitFare;
                    if (r.GivenUnitFare <= 0.0)
                        r.GivenUnitFare = r.GrossTotalUnitFare;
                    r.NetBaseYrUnitFare = Math.Max(0.0, Math.Round(r.GrossTotalUnitFare - r.TaxUsd, 2));
                }
            }
        }

        private class SeriesSegmentCandidate
        {
            public string Route { get; set; }
            public string DateRaw { get; set; }
            public string FlightNo { get; set; }
            public string ClassCode { get; set; }
            public string SegTag { get; set; }
        }

        /// <summary>
        /// Pusula Series Excel formatındaki (veya tek bacaklı parkur/tarih/Base+YR formatındaki)
        /// geçmiş talepleri yüksek öncelikli Manuel Series Referansı olarak okur.
        /// KURAL: Base+YR sütununda kaç segment olduğundan bağımsız olarak TOPLAM vergisiz ücret yazar;
        /// çoklu segmentli satırlarda bu toplam Base+YR değeri uçuş mili oranlarına göre bacaklara dağıtılır
        /// ve vergi asla tekrar düşülmez (Brüt = Base+YR + Vergi).
        /// </summary>
        public static List<PastGivenGroupFareRow> ParseManualSeriesReferenceFile(string filePath)
        {
            List<PastGivenGroupFareRow> result = new List<PastGivenGroupFareRow>();
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
                return result;

            List<KeyValuePair<int, List<string>>> rows = ReadAnyTabularRows(filePath);
            if (rows == null || rows.Count == 0)
                return result;

            string sourceFileLabel = "Manuel Series (" + Path.GetFileName(filePath) + ")";

            int headerIdx = -1;
            int colReqNo = -1, colAgency = -1, colRoute = -1, colOrig = -1, colDest = -1;
            int colDate = -1, colYm = -1, colPax = -1, colBaseYr = -1, colCurr = -1;
            int colStatus = -1, colPnr = -1, colTimeLimit = -1, colNotes = -1;

            int colDepDate1 = -1, colFlt1 = -1, colDep1 = -1, colArr1 = -1, colCls1 = -1;
            int colFlt2 = -1, colDep2 = -1, colArr2 = -1, colCls2 = -1;
            int colDepDate2 = -1, colFlt3 = -1, colDep3 = -1, colArr3 = -1, colCls3 = -1;
            int colFlt4 = -1, colDep4 = -1, colArr4 = -1, colCls4 = -1;
            bool isMultiSegSeries = false;

            int maxScan = Math.Min(rows.Count, 120);
            for (int r = 0; r < maxScan; r++)
            {
                List<string> cells = rows[r].Value;
                if (cells == null || cells.Count == 0) continue;

                int cReq = -1, cAgt = -1, cRoute = -1, cOrig = -1, cDest = -1;
                int cDt = -1, cYm = -1, cPax = -1, cBaseYr = -1, cFareFallback = -1, cCur = -1;
                int cSt = -1, cPnr = -1, cTl = -1, cNot = -1;

                int cDt1 = -1, cF1 = -1, cD1 = -1, cA1 = -1, cCl1 = -1;
                int cF2 = -1, cD2 = -1, cA2 = -1, cCl2 = -1;
                int cDt2 = -1, cF3 = -1, cD3 = -1, cA3 = -1, cCl3 = -1;
                int cF4 = -1, cD4 = -1, cA4 = -1, cCl4 = -1;
                List<int> genericClassCols = new List<int>();

                for (int c = 0; c < cells.Count; c++)
                {
                    string rawCell = (cells[c] ?? "").Trim();
                    if (string.IsNullOrEmpty(rawCell)) continue;
                    string nh = NormHeader(rawCell);
                    if (string.IsNullOrEmpty(nh)) continue;
                    string nhNoSpace = nh.Replace(" ", "");

                    if (nhNoSpace == "REQUESTNO" || nh.Contains("TALEP NO") || nh.Contains("REF NO") || nh == "REF" || nh.Contains("REFERENCE NO"))
                        cReq = c;
                    else if (nhNoSpace == "SRNAME" || nh.Contains("AGT NAME") || nh.Contains("ACENTE") || nh.Contains("AGENCY") || nh.Contains("GROUP NAME") || nh.Contains("GRUP ADI") || nh.Contains("MUSTERI"))
                        cAgt = c;
                    else if (nhNoSpace.Contains("MARKETSEMIROUTE") || nhNoSpace.Contains("SEMIROUTE") ||
                             nh == "PARKUR" || nh == "ROTA" || nh == "ROUTE" || nh == "HAT" || nh.Contains("BIRLESIK PARKUR"))
                        cRoute = c;
                    else if (nh == "DEP 1") { cD1 = c; if (cOrig < 0) cOrig = c; }
                    else if (nh == "ARR 1") { cA1 = c; if (cDest < 0) cDest = c; }
                    else if (nh == "DEP 2") cD2 = c;
                    else if (nh == "ARR 2") cA2 = c;
                    else if (nh == "DEP 3") cD3 = c;
                    else if (nh == "ARR 3") cA3 = c;
                    else if (nh == "DEP 4") cD4 = c;
                    else if (nh == "ARR 4") cA4 = c;
                    else if (nhNoSpace == "FROMAIRPORT" || nh == "FROM" || nh == "ORIG" || nh == "DEP" || nh == "KALKIS")
                        cOrig = c;
                    else if (nhNoSpace == "TOAIRPORT" || nh == "TO" || nh == "DEST" || nh == "ARR" || nh == "VARIS")
                        cDest = c;
                    else if (nh == "DEP DATE 1" || nh == "TARIH 1" || nh == "GIDIS TARIH")
                    {
                        cDt1 = c;
                        if (cDt < 0) cDt = c;
                    }
                    else if (nh == "DEP DATE 2" || nh == "TARIH 2" || nh == "DONUS TARIH")
                        cDt2 = c;
                    else if (nhNoSpace == "SCHDEPDT" || nhNoSpace == "FLIGHTYMD" || nhNoSpace == "FLIGHTDATE" ||
                             nh.Contains("UCUS TARIH") || nh == "TARIH" || nh == "DATE" || nh == "DEP DATE")
                        cDt = c;
                    else if (nhNoSpace == "FLIGHTYM" || nh == "YM" || nh == "AY")
                        cYm = c;
                    else if (nhNoSpace == "TOTALPAXCOUNT" || nhNoSpace == "ADULTCOUNT" || nh == "PAX" || nh.Contains("ADULT") || nh.Contains("YOLCU"))
                        cPax = c;
                    else if (rawCell.IndexOf("Base+YR", StringComparison.OrdinalIgnoreCase) >= 0 ||
                             nh.Contains("BASE+YR") || nh.Contains("BASE YR") || nhNoSpace == "BASEYR" || nh.Contains("NET BASE"))
                        cBaseYr = c;
                    else if (nh.Contains("VERILEN UCRET") || nh.Contains("BIRIM UCRET") || nh.Contains("KISI BASI") ||
                             nhNoSpace == "UNITFARE" || nhNoSpace == "GROUPFARE" || nhNoSpace == "GIVENUNITFARE" ||
                             nh == "UCRET" || nh == "FARE" || nh == "FIYAT" || nh == "TEKLIF")
                        cFareFallback = c;
                    else if (nh == "CURRENCY" || nh == "CURR" || nh == "DOVIZ" || nh == "PARA BIRIMI")
                        cCur = c;
                    else if (nh == "FLIGHT NO 1" || nh == "FLIGHT NO" || nh == "SEFER NO" || nh == "SEFER") cF1 = c;
                    else if (nh == "FLIGHT NO 2") cF2 = c;
                    else if (nh == "FLIGHT NO 3") cF3 = c;
                    else if (nh == "FLIGHT NO 4") cF4 = c;
                    else if (nh == "CLASS 1" || nh == "CLASS1" || nh == "SINIF 1" || nh == "SINIF1") cCl1 = c;
                    else if (nh == "CLASS 2" || nh == "CLASS2" || nh == "SINIF 2" || nh == "SINIF2") cCl2 = c;
                    else if (nh == "CLASS 3" || nh == "CLASS3" || nh == "SINIF 3" || nh == "SINIF3") cCl3 = c;
                    else if (nh == "CLASS 4" || nh == "CLASS4" || nh == "SINIF 4" || nh == "SINIF4") cCl4 = c;
                    else if (nhNoSpace == "RESCLASS" || nh == "CLASS" || nh == "SINIF" || nh.Contains("FARE BASIS"))
                        genericClassCols.Add(c);
                    else if (nhNoSpace == "GROUPREQSTATUS" || nh == "STATUS" || nh == "STATU" || nh == "DURUM")
                        cSt = c;
                    else if (nh.Contains("GRUP PNR") || nh == "PNR")
                        cPnr = c;
                    else if (nh.Contains("TIME LIMIT") || nh.Contains("OPSIYON"))
                        cTl = c;
                    else if (nh == "NOT" || nh == "NOTLAR" || nh == "NOTES")
                        cNot = c;
                }

                foreach (int gc in genericClassCols)
                {
                    if (cF3 >= 0 && gc > cF3 && cCl3 < 0) cCl3 = gc;
                    else if (cF2 >= 0 && gc > cF2 && cCl2 < 0) cCl2 = gc;
                    else if (cCl1 < 0) cCl1 = gc;
                }

                int effBaseYr = cBaseYr >= 0 ? cBaseYr : cFareFallback;
                bool hasMultiSeg = (cD1 >= 0 && cA1 >= 0) && (cD2 >= 0 || cD3 >= 0 || cF3 >= 0 || cDt2 >= 0 || cCl1 >= 0 || effBaseYr >= 0);
                bool hasSimple = (cRoute >= 0 || (cOrig >= 0 && cDest >= 0)) && (effBaseYr >= 0 || cCl1 >= 0);

                if (hasMultiSeg || hasSimple)
                {
                    headerIdx = r;
                    colReqNo = cReq;
                    colAgency = cAgt;
                    colRoute = cRoute;
                    colOrig = cOrig;
                    colDest = cDest;
                    colDate = cDt;
                    colYm = cYm;
                    colPax = cPax;
                    colBaseYr = effBaseYr;
                    colCurr = cCur;
                    colStatus = cSt;
                    colPnr = cPnr;
                    colTimeLimit = cTl;
                    colNotes = cNot;

                    colDepDate1 = cDt1 >= 0 ? cDt1 : cDt;
                    colFlt1 = cF1; colDep1 = cD1 >= 0 ? cD1 : cOrig; colArr1 = cA1 >= 0 ? cA1 : cDest; colCls1 = cCl1;
                    colFlt2 = cF2; colDep2 = cD2; colArr2 = cA2; colCls2 = cCl2;
                    colDepDate2 = cDt2; colFlt3 = cF3; colDep3 = cD3; colArr3 = cA3; colCls3 = cCl3;
                    colFlt4 = cF4; colDep4 = cD4; colArr4 = cA4; colCls4 = cCl4;
                    isMultiSegSeries = hasMultiSeg;
                    break;
                }
            }

            int startRow = headerIdx >= 0 ? headerIdx + 1 : 0;
            if (headerIdx < 0)
            {
                // Başlıksız basit düzen: Acente | Parkur | Tarih | PAX | Base+YR
                colAgency = 0;
                colRoute = 1;
                colDate = 2;
                colPax = 3;
                colBaseYr = 4;
            }

            List<RouteTaxUsdEntry> activeTaxes = RouteMileageAndTaxManager.LoadRouteTaxesUsd();

            for (int r = startRow; r < rows.Count; r++)
            {
                List<string> cells = rows[r].Value;
                if (cells == null || cells.Count == 0) continue;

                string reqNo = colReqNo >= 0 ? GetCell(cells, colReqNo) : "";
                string agt = colAgency >= 0 ? GetCell(cells, colAgency) : "";
                if (string.IsNullOrWhiteSpace(agt)) agt = "Acente";

                int pax = 0;
                if (colPax >= 0)
                    int.TryParse(Regex.Replace(GetCell(cells, colPax), @"[^\d]", ""), out pax);
                if (pax <= 0) pax = 1;

                string pnr = colPnr >= 0 ? GetCell(cells, colPnr) : "";
                string tl = colTimeLimit >= 0 ? GetCell(cells, colTimeLimit) : "";
                string st = colStatus >= 0 ? GetCell(cells, colStatus) : "";
                string extraNote = colNotes >= 0 ? GetCell(cells, colNotes) : "";
                string rowCur = colCurr >= 0 ? GetCell(cells, colCurr).Trim().ToUpperInvariant() : "";

                // 1) Satırdaki tüm aktif segmentleri topla (1, 2, 3 veya 4 segment)
                List<SeriesSegmentCandidate> segs = new List<SeriesSegmentCandidate>();
                if (isMultiSegSeries)
                {
                    string dt1Raw = colDepDate1 >= 0 ? GetCell(cells, colDepDate1) : "";
                    string dt2Raw = colDepDate2 >= 0 ? GetCell(cells, colDepDate2) : "";
                    string effDt2 = !string.IsNullOrWhiteSpace(dt2Raw) ? dt2Raw : dt1Raw;

                    TryAppendSeriesCandidate(segs, colDep1 >= 0 ? GetCell(cells, colDep1) : "", colArr1 >= 0 ? GetCell(cells, colArr1) : "", dt1Raw, colFlt1 >= 0 ? GetCell(cells, colFlt1) : "", colCls1 >= 0 ? GetCell(cells, colCls1) : "", "Seg1 (Gidiş)");
                    TryAppendSeriesCandidate(segs, colDep2 >= 0 ? GetCell(cells, colDep2) : "", colArr2 >= 0 ? GetCell(cells, colArr2) : "", dt1Raw, colFlt2 >= 0 ? GetCell(cells, colFlt2) : "", colCls2 >= 0 ? GetCell(cells, colCls2) : "", "Seg2 (Gidiş Aktarma)");
                    TryAppendSeriesCandidate(segs, colDep3 >= 0 ? GetCell(cells, colDep3) : "", colArr3 >= 0 ? GetCell(cells, colArr3) : "", effDt2, colFlt3 >= 0 ? GetCell(cells, colFlt3) : "", colCls3 >= 0 ? GetCell(cells, colCls3) : "", "Seg3 (Dönüş)");
                    TryAppendSeriesCandidate(segs, colDep4 >= 0 ? GetCell(cells, colDep4) : "", colArr4 >= 0 ? GetCell(cells, colArr4) : "", effDt2, colFlt4 >= 0 ? GetCell(cells, colFlt4) : "", colCls4 >= 0 ? GetCell(cells, colCls4) : "", "Seg4 (Dönüş Aktarma)");

                    // Eğer DEP 1/ARR 1 boş ama ROTA/PARKUR sütunu doluysa ordan çek
                    if (segs.Count == 0 && colRoute >= 0)
                    {
                        List<string> rList = ExtractAllSemiRoutesFromText(GetCell(cells, colRoute));
                        for (int ri = 0; ri < rList.Count; ri++)
                        {
                            segs.Add(new SeriesSegmentCandidate
                            {
                                Route = rList[ri],
                                DateRaw = (ri >= 1 && !string.IsNullOrWhiteSpace(dt2Raw)) ? dt2Raw : dt1Raw,
                                FlightNo = ri == 0 && colFlt1 >= 0 ? GetCell(cells, colFlt1) : "",
                                ClassCode = colCls1 >= 0 ? GetCell(cells, colCls1) : "",
                                SegTag = rList.Count == 1 ? "Tek Yön" : (ri == 0 ? "Gidiş" : "Dönüş")
                            });
                        }
                    }
                }
                else
                {
                    string rawRoute = colRoute >= 0 ? GetCell(cells, colRoute) : "";
                    if (string.IsNullOrWhiteSpace(rawRoute) && colOrig >= 0 && colDest >= 0)
                    {
                        string o = GetCell(cells, colOrig);
                        string d = GetCell(cells, colDest);
                        if (!string.IsNullOrWhiteSpace(o) && !string.IsNullOrWhiteSpace(d))
                            rawRoute = o + "-" + d;
                    }
                    string dt1Raw = colDate >= 0 ? GetCell(cells, colDate) : "";
                    string dt2Raw = colDepDate2 >= 0 ? GetCell(cells, colDepDate2) : "";
                    List<string> rList = ExtractAllSemiRoutesFromText(rawRoute);
                    for (int ri = 0; ri < rList.Count; ri++)
                    {
                        segs.Add(new SeriesSegmentCandidate
                        {
                            Route = rList[ri],
                            DateRaw = (ri >= 1 && !string.IsNullOrWhiteSpace(dt2Raw)) ? dt2Raw : dt1Raw,
                            FlightNo = colFlt1 >= 0 ? GetCell(cells, colFlt1) : "",
                            ClassCode = colCls1 >= 0 ? GetCell(cells, colCls1) : "",
                            SegTag = rList.Count == 1 ? "Tek Yön" : (ri == 0 ? "Gidiş" : "Dönüş")
                        });
                    }
                }

                if (segs.Count == 0)
                    continue;

                // 2) Toplam Base+YR ücretini oku (kaç segment olduğundan bağımsız olarak satırın TOPLAM vergisiz ücreti)
                double totalJourneyBaseYr = 0.0;
                string baseYrCur = "";
                if (colBaseYr >= 0)
                {
                    string rawBaseYr = GetCell(cells, colBaseYr);
                    TryExtractFareFromClassOrText(rawBaseYr, out totalJourneyBaseYr, out baseYrCur);
                }

                string effectiveCurr = !string.IsNullOrWhiteSpace(rowCur) ? rowCur : (!string.IsNullOrWhiteSpace(baseYrCur) ? baseYrCur : "USD");

                List<string> activeRoutes = segs.Select(x => x.Route).ToList();
                string fullItinerary = string.Join(" ➔ ", activeRoutes.ToArray());
                int[] segMiles;
                int totMiles;
                double[] mileShares = RouteMileageAndTaxManager.CalculateMileageProrationShares(activeRoutes, out segMiles, out totMiles);

                double[] legNetBaseYrArr = new double[segs.Count];
                if (totalJourneyBaseYr > 0.0)
                {
                    for (int i = 0; i < segs.Count; i++)
                    {
                        legNetBaseYrArr[i] = Math.Round(totalJourneyBaseYr * mileShares[i], 2);
                    }
                }
                else
                {
                    // Base+YR hücresi boşsa CLASS kodlarındaki ücretlerden (örn. 6MSTE390) geri dönüş olarak oku
                    double sumCls = 0.0;
                    int clsFoundCnt = 0;
                    double singleFoundCls = 0.0;
                    for (int i = 0; i < segs.Count; i++)
                    {
                        double cf;
                        string cc;
                        if (TryExtractFareFromClassOrText(segs[i].ClassCode, out cf, out cc) && cf > 0.0)
                        {
                            legNetBaseYrArr[i] = Math.Round(cf, 2);
                            sumCls += legNetBaseYrArr[i];
                            clsFoundCnt++;
                            singleFoundCls = legNetBaseYrArr[i];
                            if (string.IsNullOrWhiteSpace(rowCur) && !string.IsNullOrWhiteSpace(cc))
                                effectiveCurr = cc;
                        }
                    }
                    if (clsFoundCnt == 0)
                        continue;

                    if (clsFoundCnt == 1 && segs.Count > 1)
                    {
                        totalJourneyBaseYr = singleFoundCls;
                        for (int i = 0; i < segs.Count; i++)
                            legNetBaseYrArr[i] = Math.Round(totalJourneyBaseYr * mileShares[i], 2);
                    }
                    else
                    {
                        double avgNonZero = sumCls / clsFoundCnt;
                        totalJourneyBaseYr = 0.0;
                        for (int i = 0; i < segs.Count; i++)
                        {
                            if (legNetBaseYrArr[i] <= 0.0)
                                legNetBaseYrArr[i] = Math.Round(avgNonZero, 2);
                            totalJourneyBaseYr += legNetBaseYrArr[i];
                        }
                        totalJourneyBaseYr = Math.Round(totalJourneyBaseYr, 2);
                    }
                }

                string ymFallback = colYm >= 0 ? GetCell(cells, colYm) : "";
                string tlFormatted = tl ?? "";
                DateTime tlDt;
                if (!string.IsNullOrWhiteSpace(tlFormatted) && TryParseFlexibleDate(tlFormatted, out tlDt))
                    tlFormatted = tlDt.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);

                for (int i = 0; i < segs.Count; i++)
                {
                    SeriesSegmentCandidate seg = segs[i];
                    double legNetBaseYr = legNetBaseYrArr[i];
                    if (legNetBaseYr <= 0.0) continue;

                    DateTime parsedDt;
                    DateTime? dtNull = null;
                    if (TryParseFlexibleDate(seg.DateRaw, out parsedDt))
                        dtNull = parsedDt;

                    int ymY, ymM;
                    string normYm = NormalizeFlightYm(ymFallback, dtNull, out ymY, out ymM);

                    double taxUsd = Math.Round(RouteMileageAndTaxManager.GetTaxUsdForRoute(seg.Route, activeTaxes), 2);
                    double grossFare = Math.Round(legNetBaseYr + taxUsd, 2);
                    string grpCat = !string.IsNullOrWhiteSpace(seg.ClassCode)
                        ? RouteMileageAndTaxManager.ClassifyGroupCategoryByClass(seg.ClassCode)
                        : "Seri";

                    List<string> noteParts = new List<string>();
                    noteParts.Add(string.Format(CultureInfo.InvariantCulture, "⭐ Manuel Series | Toplam Base+YR: {0:0} {1}", totalJourneyBaseYr, effectiveCurr));
                    if (segs.Count > 1)
                        noteParts.Add(string.Format(CultureInfo.InvariantCulture, "{0} (Mil Payı: %{1:0.#})", seg.SegTag, mileShares[i] * 100.0));
                    if (!string.IsNullOrWhiteSpace(seg.FlightNo)) noteParts.Add("Sefer: " + seg.FlightNo);
                    if (!string.IsNullOrWhiteSpace(pnr)) noteParts.Add("PNR: " + pnr);
                    if (!string.IsNullOrWhiteSpace(extraNote)) noteParts.Add(extraNote);

                    result.Add(new PastGivenGroupFareRow
                    {
                        RequestNo = reqNo,
                        AgencyName = agt,
                        MarketSemiRoute = seg.Route,
                        FullRequestRoutes = fullItinerary,
                        SegmentCount = segs.Count,
                        FlightDateText = dtNull.HasValue ? dtNull.Value.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : (seg.DateRaw ?? ""),
                        ParsedFlightDate = dtNull,
                        FlightYm = normYm,
                        Year = dtNull.HasValue ? dtNull.Value.Year : ymY,
                        Month = dtNull.HasValue ? dtNull.Value.Month : ymM,
                        Day = dtNull.HasValue ? dtNull.Value.Day : 0,
                        PaxCount = pax,
                        GivenUnitFare = grossFare,
                        GrossTotalUnitFare = grossFare,
                        TaxUsd = taxUsd,
                        NetBaseYrUnitFare = legNetBaseYr,
                        TotalAmount = Math.Round(grossFare * pax, 2),
                        Currency = effectiveCurr,
                        ResClass = seg.ClassCode ?? "",
                        GroupCategory = grpCat,
                        RouteMiles = segMiles[i],
                        TotalJourneyMiles = totMiles,
                        MileageSharePct = Math.Round(mileShares[i] * 100.0, 2),
                        Status = !string.IsNullOrWhiteSpace(st) ? st.Trim().ToUpperInvariant() : (!string.IsNullOrWhiteSpace(pnr) ? "PNR:" + pnr : "MANUEL"),
                        OfferDateText = tlFormatted,
                        Notes = string.Join(" | ", noteParts.ToArray()),
                        IsManualReference = true,
                        IsFareNetBaseYr = true,
                        JourneyBaseYrTotal = Math.Round(totalJourneyBaseYr, 2),
                        SourceLabel = sourceFileLabel
                    });
                }
            }

            return result;
        }

        private static void TryAppendSeriesCandidate(
            List<SeriesSegmentCandidate> segs,
            string dep,
            string arr,
            string dateRaw,
            string fltNo,
            string clsCode,
            string segTag)
        {
            if (string.IsNullOrWhiteSpace(dep) || string.IsNullOrWhiteSpace(arr))
                return;
            string normR = NormalizeMarketSemiRoute(dep + "-" + arr);
            if (string.IsNullOrWhiteSpace(normR) || !Regex.IsMatch(normR, @"^[A-Z]{3}-[A-Z]{3}$"))
                return;
            segs.Add(new SeriesSegmentCandidate
            {
                Route = normR,
                DateRaw = dateRaw ?? "",
                FlightNo = (fltNo ?? "").Trim(),
                ClassCode = (clsCode ?? "").Trim(),
                SegTag = segTag ?? ""
            });
        }

        private class MasterAllDataSegmentRow
        {
            public string RequestNo { get; set; }
            public string SrName { get; set; }
            public string GroupOfferDate { get; set; }
            public string RequestType { get; set; }
            public int AdultCount { get; set; }
            public int TotalPaxCount { get; set; }
            public string GroupReqStatus { get; set; }
            public string SchDepDt { get; set; }
            public string FlightNo { get; set; }
            public string FromAirport { get; set; }
            public string ToAirport { get; set; }
            public string ResClass { get; set; }
            public double TotalAmount { get; set; }
            public string Currency { get; set; }
        }

        public static string GetLocalMasterCacheFilePath()
        {
            string dataDir = Path.Combine(AppConfig.AppBaseDir, "data");
            return Path.Combine(dataDir, "master_all_data.tsv");
        }

        private static List<MasterAllDataSegmentRow> LoadPricedMasterPoolSegmentRows(AppConfig cfg, string customMasterTsvPath)
        {
            List<MasterAllDataSegmentRow> result = new List<MasterAllDataSegmentRow>();
            string path = !string.IsNullOrWhiteSpace(customMasterTsvPath)
                ? customMasterTsvPath
                : ((cfg != null && !string.IsNullOrWhiteSpace(cfg.LastAllDataFilePath) && File.Exists(cfg.LastAllDataFilePath))
                    ? cfg.LastAllDataFilePath
                    : GetLocalMasterCacheFilePath());
            if (string.IsNullOrEmpty(path) || !File.Exists(path))
                return result;

            try
            {
                using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 65536))
                using (StreamReader sr = new StreamReader(fs, Encoding.UTF8, true, 65536))
                {
                    bool firstLine = true;
                    while (!sr.EndOfStream)
                    {
                        string line = sr.ReadLine();
                        if (firstLine)
                        {
                            firstLine = false;
                            if (line != null && line.StartsWith("RequestNo	", StringComparison.OrdinalIgnoreCase))
                                continue;
                        }
                        if (string.IsNullOrEmpty(line)) continue;
                        string[] p = line.Split('	');
                        if (p.Length <= 23) continue;

                        string rawAmt = p[23];
                        if (string.IsNullOrEmpty(rawAmt) || rawAmt == "0" || rawAmt == "0.0" || rawAmt == "0,0")
                            continue;

                        double totAmt = ParseMasterDoubleSafe(rawAmt);
                        if (totAmt <= 0.0)
                            continue;

                        int adultCnt = 0;
                        int totalPaxCnt = 0;
                        int.TryParse((p[10] ?? "").Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out adultCnt);
                        int.TryParse((p[13] ?? "").Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out totalPaxCnt);

                        result.Add(new MasterAllDataSegmentRow
                        {
                            RequestNo = p[0],
                            SrName = p[5],
                            GroupOfferDate = p[8],
                            RequestType = p[9],
                            AdultCount = adultCnt,
                            TotalPaxCount = totalPaxCnt,
                            GroupReqStatus = p[14],
                            SchDepDt = p[15],
                            FlightNo = p[16],
                            FromAirport = p[17],
                            ToAirport = p[18],
                            ResClass = p[19],
                            TotalAmount = totAmt,
                            Currency = p.Length > 24 ? p[24] : "USD"
                        });
                    }
                }
            }
            catch { }

            return result;
        }

        private static double ParseMasterDoubleSafe(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return 0.0;
            string s = raw.Trim().Replace(" ", "");
            double val;
            if (double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out val))
                return val;
            if (s.Contains(",") && !s.Contains("."))
            {
                if (double.TryParse(s.Replace(",", "."), NumberStyles.Any, CultureInfo.InvariantCulture, out val))
                    return val;
            }
            if (double.TryParse(s, NumberStyles.Any, new CultureInfo("tr-TR"), out val))
                return val;
            return 0.0;
        }

        private static Dictionary<string, string> _cachedMasterStatusMap;
        private static DateTime _cachedMasterStatusFileTime = DateTime.MinValue;

        private static Dictionary<string, string> LoadMasterPoolStatusMapFast()
        {
            try
            {
                string path = GetLocalMasterCacheFilePath();
                if (string.IsNullOrEmpty(path) || !File.Exists(path))
                    return new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

                DateTime lastWrite = File.GetLastWriteTimeUtc(path);
                if (_cachedMasterStatusMap != null && _cachedMasterStatusFileTime == lastWrite)
                    return _cachedMasterStatusMap;

                Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                using (StreamReader sr = new StreamReader(path, Encoding.UTF8, true))
                {
                    string header = sr.ReadLine();
                    string line;
                    while ((line = sr.ReadLine()) != null)
                    {
                        if (string.IsNullOrEmpty(line)) continue;
                        int tab1 = line.IndexOf('\t');
                        if (tab1 <= 0) continue;
                        int tab2 = line.IndexOf('\t', tab1 + 1);
                        if (tab2 <= tab1) continue;
                        string reqNo = line.Substring(0, tab1).Trim();
                        string st = line.Substring(tab1 + 1, tab2 - tab1 - 1).Trim().ToUpperInvariant();
                        if (!string.IsNullOrEmpty(reqNo) && !string.IsNullOrEmpty(st))
                            map[reqNo] = st;
                    }
                }
                _cachedMasterStatusMap = map;
                _cachedMasterStatusFileTime = lastWrite;
                return map;
            }
            catch
            {
                return new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            }
        }

        // =====================================================================
        // 5. KALICI VERİ HAVUZU KAYDETME / YÜKLEME (TSV CACHE - HIZLI OKUMA)
        // =====================================================================
    }
}
