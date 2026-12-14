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
        public static void SaveCompanyMetricsToCache(string cacheFilePath, List<CompanyFlightMetricRow> rows)
        {
            if (string.IsNullOrWhiteSpace(cacheFilePath)) return;
            try
            {
                StringBuilder sb = new StringBuilder();
                sb.AppendLine("MARKET_SEMIROUTE\tFLIGHT_YM\tFLIGHT_YMD\tLF\tUNIT_REV\tLF_L\tUNIT_REV_L\tPAX\tPAX_L\tCAP\tCAP_L\tCYCLE\tRASK\tRASK_L\tNET_YR_REV\tKB_GELIR\tCURRENCY\tFLIGHT_NO\tDATASET");
                if (rows != null)
                {
                    foreach (CompanyFlightMetricRow r in rows)
                    {
                        if (r == null) continue;
                        int cyc = Math.Max(1, r.CycleCount);
                        double totalCapForCache = r.RawTotalCap > 0 ? r.RawTotalCap : (r.Capacity * cyc);
                        int totalPaxForCache = r.SoldPax * cyc;
                        sb.Append(CleanTsv(r.MarketSemiRoute)).Append('\t')
                          .Append(CleanTsv(r.FlightYm)).Append('\t')
                          .Append(CleanTsv(r.FlightYmd)).Append('\t')
                          .Append(r.LoadFactorPct.ToString("0.##", CultureInfo.InvariantCulture)).Append('\t')
                          .Append(r.UnitRev.ToString("0.##", CultureInfo.InvariantCulture)).Append('\t')
                          .Append(r.LfLastYearPct.ToString("0.##", CultureInfo.InvariantCulture)).Append('\t')
                          .Append(r.UnitRevLastYear.ToString("0.##", CultureInfo.InvariantCulture)).Append('\t')
                          .Append(totalPaxForCache.ToString(CultureInfo.InvariantCulture)).Append('\t')
                          .Append(r.PaxLastYear.ToString(CultureInfo.InvariantCulture)).Append('\t')
                          .Append(totalCapForCache.ToString("0.##", CultureInfo.InvariantCulture)).Append('\t')
                          .Append(r.CapLastYear.ToString(CultureInfo.InvariantCulture)).Append('\t')
                          .Append(cyc.ToString(CultureInfo.InvariantCulture)).Append('\t')
                          .Append(r.Rask.ToString("0.##", CultureInfo.InvariantCulture)).Append('\t')
                          .Append(r.RaskLastYear.ToString("0.##", CultureInfo.InvariantCulture)).Append('\t')
                          .Append(r.NetYrRev.ToString("0.##", CultureInfo.InvariantCulture)).Append('\t')
                          .Append(r.KbGelir.ToString("0.##", CultureInfo.InvariantCulture)).Append('\t')
                          .Append(CleanTsv(r.Currency)).Append('\t')
                          .Append(CleanTsv(r.FlightNo)).Append('\t')
                          .Append(CleanTsv(r.SourceDataset)).AppendLine();
                    }
                }
                File.WriteAllText(cacheFilePath, sb.ToString(), Encoding.UTF8);
                string fn = Path.GetFileName(cacheFilePath);
                if (!string.IsNullOrWhiteSpace(fn))
                {
                }
            }
            catch { }
        }

        public static List<CompanyFlightMetricRow> LoadCompanyMetricsFromCache(string cacheFilePath, string datasetTag, int defaultCap)
        {
            if (string.IsNullOrWhiteSpace(cacheFilePath) || !File.Exists(cacheFilePath))
                return new List<CompanyFlightMetricRow>();
            try
            {
                return ParseCompanyFlightReport(cacheFilePath, datasetTag, defaultCap);
            }
            catch
            {
                return new List<CompanyFlightMetricRow>();
            }
        }

        public static void SavePastGivenFaresToCache(List<PastGivenGroupFareRow> rows)
        {
            try
            {
                using (FileStream fs = new FileStream(PastGivenFaresCacheFilePath, FileMode.Create, FileAccess.Write, FileShare.Read, 65536))
                using (StreamWriter sw = new StreamWriter(fs, Encoding.UTF8, 65536))
                {
                    sw.WriteLine("REQUEST_NO\tAGENCY_NAME\tMARKET_SEMIROUTE\tFLIGHT_YMD\tFLIGHT_YM\tPAX\tGIVEN_UNIT_FARE\tTOTAL_AMOUNT\tCURRENCY\tRES_CLASS\tSTATUS\tOFFER_DATE\tNOTES\tFULL_REQUEST_ROUTES\tSEG_COUNT\tGROUP_CATEGORY\tROUTE_MILES\tTOTAL_MILES\tMILE_SHARE_PCT\tTAX_USD\tNET_BASE_YR");
                    if (rows != null)
                    {
                        StringBuilder lineSb = new StringBuilder(256);
                        foreach (PastGivenGroupFareRow r in rows)
                        {
                            if (r == null) continue;
                            lineSb.Clear();
                            lineSb.Append(CleanTsv(r.RequestNo)).Append('\t')
                                  .Append(CleanTsv(r.AgencyName)).Append('\t')
                                  .Append(CleanTsv(r.MarketSemiRoute)).Append('\t')
                                  .Append(CleanTsv(r.FlightDateText)).Append('\t')
                                  .Append(CleanTsv(r.FlightYm)).Append('\t')
                                  .Append(r.PaxCount.ToString(CultureInfo.InvariantCulture)).Append('\t')
                                  .Append(r.GivenUnitFare.ToString("0.##", CultureInfo.InvariantCulture)).Append('\t')
                                  .Append(r.TotalAmount.ToString("0.##", CultureInfo.InvariantCulture)).Append('\t')
                                  .Append(CleanTsv(r.Currency)).Append('\t')
                                  .Append(CleanTsv(r.ResClass)).Append('\t')
                                  .Append(CleanTsv(r.Status)).Append('\t')
                                  .Append(CleanTsv(r.OfferDateText)).Append('\t')
                                  .Append(CleanTsv(r.Notes)).Append('\t')
                                  .Append(CleanTsv(r.FullRequestRoutes)).Append('\t')
                                  .Append(r.SegmentCount.ToString(CultureInfo.InvariantCulture)).Append('\t')
                                  .Append(CleanTsv(r.GroupCategory)).Append('\t')
                                  .Append(r.RouteMiles.ToString(CultureInfo.InvariantCulture)).Append('\t')
                                  .Append(r.TotalJourneyMiles.ToString(CultureInfo.InvariantCulture)).Append('\t')
                                  .Append(r.MileageSharePct.ToString("0.##", CultureInfo.InvariantCulture)).Append('\t')
                                  .Append(r.TaxUsd.ToString("0.##", CultureInfo.InvariantCulture)).Append('\t')
                                  .Append(r.NetBaseYrUnitFare.ToString("0.##", CultureInfo.InvariantCulture));
                            sw.WriteLine(lineSb.ToString());
                        }
                    }
                }
            }
            catch { }
        }

        public static List<PastGivenGroupFareRow> LoadPastGivenFaresFromCache()
        {
            List<PastGivenGroupFareRow> list = new List<PastGivenGroupFareRow>(65536);
            if (!File.Exists(PastGivenFaresCacheFilePath))
                return list;
            try
            {
                bool anyNeedsEnrich = false;
                using (FileStream fs = new FileStream(PastGivenFaresCacheFilePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 65536))
                using (StreamReader sr = new StreamReader(fs, Encoding.UTF8, true, 65536))
                {
                    string headerLine = sr.ReadLine();
                    if (headerLine == null) return list;

                    string line;
                    while ((line = sr.ReadLine()) != null)
                    {
                        if (string.IsNullOrWhiteSpace(line)) continue;
                        string[] p = line.Split('\t');
                        if (p.Length < 7) continue;

                        string reqNo = p[0].Trim();
                        string agt = p[1].Trim();
                        string route = NormalizeMarketSemiRoute(p[2]);
                        string ymd = p[3].Trim();
                        string ym = p[4].Trim();
                        int pax = 1;
                        int.TryParse(p[5].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out pax);
                        double unitFare = ParseFlexibleDouble(p[6]);
                        double totalAmt = p.Length > 7 ? ParseFlexibleDouble(p[7]) : (unitFare * pax);
                        string cur = p.Length > 8 && !string.IsNullOrWhiteSpace(p[8]) ? p[8].Trim() : "USD";
                        string cls = p.Length > 9 ? p[9].Trim() : "";
                        string st = p.Length > 10 ? p[10].Trim() : "";
                        string offDt = p.Length > 11 ? p[11].Trim() : "";
                        string notes = p.Length > 12 ? p[12].Trim() : "";
                        string fullRoutes = p.Length > 13 ? p[13].Trim() : "";
                        int segCnt = 1;
                        if (p.Length > 14) int.TryParse(p[14].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out segCnt);
                        string grpCat = p.Length > 15 ? p[15].Trim() : "";
                        int rMiles = 0;
                        if (p.Length > 16) int.TryParse(p[16].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out rMiles);
                        int totMiles = 0;
                        if (p.Length > 17) int.TryParse(p[17].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out totMiles);
                        double sharePct = p.Length > 18 ? ParseFlexibleDouble(p[18]) : 0.0;
                        double taxUsd = p.Length > 19 ? ParseFlexibleDouble(p[19]) : 0.0;
                        double netBaseYr = p.Length > 20 ? ParseFlexibleDouble(p[20]) : Math.Max(0.0, Math.Round(unitFare - taxUsd, 2));

                        if (p.Length < 21 || string.IsNullOrEmpty(grpCat) || rMiles <= 0)
                            anyNeedsEnrich = true;

                        DateTime dt;
                        DateTime? dtNull = null;
                        if (TryParseFlexibleDate(ymd, out dt))
                            dtNull = dt;

                        int yVal = dtNull.HasValue ? dtNull.Value.Year : 0;
                        int mVal = dtNull.HasValue ? dtNull.Value.Month : 0;
                        int dVal = dtNull.HasValue ? dtNull.Value.Day : 0;
                        if ((yVal <= 0 || mVal <= 0) && !string.IsNullOrEmpty(ym))
                        {
                            int ymY, ymM;
                            NormalizeFlightYm(ym, dtNull, out ymY, out ymM);
                            if (yVal <= 0) yVal = ymY;
                            if (mVal <= 0) mVal = ymM;
                        }

                        list.Add(new PastGivenGroupFareRow
                        {
                            RequestNo = reqNo,
                            AgencyName = agt,
                            MarketSemiRoute = route,
                            FullRequestRoutes = !string.IsNullOrEmpty(fullRoutes) ? fullRoutes : route,
                            SegmentCount = Math.Max(1, segCnt),
                            FlightDateText = ymd,
                            ParsedFlightDate = dtNull,
                            FlightYm = ym,
                            Year = yVal,
                            Month = mVal,
                            Day = dVal,
                            PaxCount = Math.Max(1, pax),
                            GivenUnitFare = unitFare,
                            GrossTotalUnitFare = unitFare,
                            TaxUsd = taxUsd,
                            NetBaseYrUnitFare = netBaseYr,
                            TotalAmount = totalAmt,
                            Currency = cur,
                            ResClass = cls,
                            GroupCategory = grpCat,
                            RouteMiles = rMiles,
                            TotalJourneyMiles = totMiles > 0 ? totMiles : rMiles,
                            MileageSharePct = sharePct > 0 ? sharePct : 100.0,
                            Status = st,
                            OfferDateText = offDt,
                            Notes = notes
                        });
                    }
                }

                if (anyNeedsEnrich)
                    EnrichAndProratePoolFares(list);

                return list;
            }
            catch
            {
                return new List<PastGivenGroupFareRow>();
            }
        }

        public static void SaveManualSeriesReferencesToCache(List<PastGivenGroupFareRow> rows)
        {
            try
            {
                using (FileStream fs = new FileStream(ManualSeriesRefsCacheFilePath, FileMode.Create, FileAccess.Write, FileShare.Read, 65536))
                using (StreamWriter sw = new StreamWriter(fs, new UTF8Encoding(true), 65536))
                {
                    sw.WriteLine("REQUEST_NO\tAGENCY_NAME\tMARKET_SEMIROUTE\tFLIGHT_YMD\tFLIGHT_YM\tPAX\tGIVEN_UNIT_FARE\tTOTAL_AMOUNT\tCURRENCY\tRES_CLASS\tSTATUS\tOFFER_DATE\tNOTES\tFULL_REQUEST_ROUTES\tSEG_COUNT\tGROUP_CATEGORY\tROUTE_MILES\tTOTAL_MILES\tMILE_SHARE_PCT\tTAX_USD\tNET_BASE_YR\tIS_MANUAL_REF\tIS_FARE_NET_BASE_YR\tJOURNEY_BASE_YR_TOTAL\tSOURCE_LABEL");
                    if (rows != null)
                    {
                        StringBuilder lineSb = new StringBuilder(320);
                        foreach (PastGivenGroupFareRow r in rows)
                        {
                            if (r == null) continue;
                            lineSb.Clear();
                            lineSb.Append(CleanTsv(r.RequestNo)).Append('\t')
                                  .Append(CleanTsv(r.AgencyName)).Append('\t')
                                  .Append(CleanTsv(r.MarketSemiRoute)).Append('\t')
                                  .Append(CleanTsv(r.FlightDateText)).Append('\t')
                                  .Append(CleanTsv(r.FlightYm)).Append('\t')
                                  .Append(r.PaxCount.ToString(CultureInfo.InvariantCulture)).Append('\t')
                                  .Append(r.GivenUnitFare.ToString("0.##", CultureInfo.InvariantCulture)).Append('\t')
                                  .Append(r.TotalAmount.ToString("0.##", CultureInfo.InvariantCulture)).Append('\t')
                                  .Append(CleanTsv(r.Currency)).Append('\t')
                                  .Append(CleanTsv(r.ResClass)).Append('\t')
                                  .Append(CleanTsv(r.Status)).Append('\t')
                                  .Append(CleanTsv(r.OfferDateText)).Append('\t')
                                  .Append(CleanTsv(r.Notes)).Append('\t')
                                  .Append(CleanTsv(r.FullRequestRoutes)).Append('\t')
                                  .Append(r.SegmentCount.ToString(CultureInfo.InvariantCulture)).Append('\t')
                                  .Append(CleanTsv(r.GroupCategory)).Append('\t')
                                  .Append(r.RouteMiles.ToString(CultureInfo.InvariantCulture)).Append('\t')
                                  .Append(r.TotalJourneyMiles.ToString(CultureInfo.InvariantCulture)).Append('\t')
                                  .Append(r.MileageSharePct.ToString("0.##", CultureInfo.InvariantCulture)).Append('\t')
                                  .Append(r.TaxUsd.ToString("0.##", CultureInfo.InvariantCulture)).Append('\t')
                                  .Append(r.NetBaseYrUnitFare.ToString("0.##", CultureInfo.InvariantCulture)).Append('\t')
                                  .Append("1").Append('\t')
                                  .Append(r.IsFareNetBaseYr ? "1" : "0").Append('\t')
                                  .Append(r.JourneyBaseYrTotal.ToString("0.##", CultureInfo.InvariantCulture)).Append('\t')
                                  .Append(CleanTsv(string.IsNullOrWhiteSpace(r.SourceLabel) ? "Manuel Series" : r.SourceLabel));
                            sw.WriteLine(lineSb.ToString());
                        }
                    }
                }
            }
            catch { }
        }

        public static List<PastGivenGroupFareRow> LoadManualSeriesReferencesFromCache()
        {
            List<PastGivenGroupFareRow> list = new List<PastGivenGroupFareRow>();
            if (!File.Exists(ManualSeriesRefsCacheFilePath))
                return list;
            try
            {
                using (FileStream fs = new FileStream(ManualSeriesRefsCacheFilePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 65536))
                using (StreamReader sr = new StreamReader(fs, Encoding.UTF8, true, 65536))
                {
                    string headerLine = sr.ReadLine();
                    if (headerLine == null) return list;

                    string line;
                    while ((line = sr.ReadLine()) != null)
                    {
                        if (string.IsNullOrWhiteSpace(line)) continue;
                        string[] p = line.Split('\t');
                        if (p.Length < 7) continue;

                        string reqNo = p[0].Trim();
                        string agt = p[1].Trim();
                        string route = NormalizeMarketSemiRoute(p[2]);
                        string ymd = p[3].Trim();
                        string ym = p[4].Trim();
                        int pax = 1;
                        int.TryParse(p[5].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out pax);
                        double unitFare = ParseFlexibleDouble(p[6]);
                        double totalAmt = p.Length > 7 ? ParseFlexibleDouble(p[7]) : (unitFare * pax);
                        string cur = p.Length > 8 && !string.IsNullOrWhiteSpace(p[8]) ? p[8].Trim() : "USD";
                        string cls = p.Length > 9 ? p[9].Trim() : "";
                        string st = p.Length > 10 ? p[10].Trim() : "MANUEL";
                        string offDt = p.Length > 11 ? p[11].Trim() : "";
                        string notes = p.Length > 12 ? p[12].Trim() : "";
                        string fullRoutes = p.Length > 13 ? p[13].Trim() : "";
                        int segCnt = 1;
                        if (p.Length > 14) int.TryParse(p[14].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out segCnt);
                        string grpCat = p.Length > 15 && !string.IsNullOrWhiteSpace(p[15]) ? p[15].Trim() : "Seri";
                        int rMiles = 0;
                        if (p.Length > 16) int.TryParse(p[16].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out rMiles);
                        int totMiles = 0;
                        if (p.Length > 17) int.TryParse(p[17].Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out totMiles);
                        double sharePct = p.Length > 18 ? ParseFlexibleDouble(p[18]) : 100.0;
                        double taxUsd = p.Length > 19 ? ParseFlexibleDouble(p[19]) : 0.0;
                        double netBaseYr = p.Length > 20 ? ParseFlexibleDouble(p[20]) : Math.Max(0.0, Math.Round(unitFare - taxUsd, 2));
                        bool isNetBaseYr = p.Length <= 22 || p[22].Trim() != "0";
                        double journeyBaseYr = p.Length > 23 ? ParseFlexibleDouble(p[23]) : netBaseYr;
                        string srcLabel = p.Length > 24 && !string.IsNullOrWhiteSpace(p[24]) ? p[24].Trim() : "Manuel Series";

                        DateTime dt;
                        DateTime? dtNull = null;
                        if (TryParseFlexibleDate(ymd, out dt))
                            dtNull = dt;

                        int yVal = dtNull.HasValue ? dtNull.Value.Year : 0;
                        int mVal = dtNull.HasValue ? dtNull.Value.Month : 0;
                        int dVal = dtNull.HasValue ? dtNull.Value.Day : 0;
                        if ((yVal <= 0 || mVal <= 0) && !string.IsNullOrEmpty(ym))
                        {
                            int ymY, ymM;
                            NormalizeFlightYm(ym, dtNull, out ymY, out ymM);
                            if (yVal <= 0) yVal = ymY;
                            if (mVal <= 0) mVal = ymM;
                        }

                        list.Add(new PastGivenGroupFareRow
                        {
                            RequestNo = reqNo,
                            AgencyName = agt,
                            MarketSemiRoute = route,
                            FullRequestRoutes = !string.IsNullOrEmpty(fullRoutes) ? fullRoutes : route,
                            SegmentCount = Math.Max(1, segCnt),
                            FlightDateText = ymd,
                            ParsedFlightDate = dtNull,
                            FlightYm = ym,
                            Year = yVal,
                            Month = mVal,
                            Day = dVal,
                            PaxCount = Math.Max(1, pax),
                            GivenUnitFare = unitFare,
                            GrossTotalUnitFare = unitFare,
                            TaxUsd = taxUsd,
                            NetBaseYrUnitFare = netBaseYr,
                            TotalAmount = totalAmt,
                            Currency = cur,
                            ResClass = cls,
                            GroupCategory = grpCat,
                            RouteMiles = rMiles > 0 ? rMiles : RouteMileageAndTaxManager.GetRouteMiles(route),
                            TotalJourneyMiles = totMiles > 0 ? totMiles : rMiles,
                            MileageSharePct = sharePct > 0 ? sharePct : 100.0,
                            Status = st,
                            OfferDateText = offDt,
                            Notes = notes,
                            IsManualReference = true,
                            IsFareNetBaseYr = isNetBaseYr,
                            JourneyBaseYrTotal = journeyBaseYr > 0 ? journeyBaseYr : netBaseYr,
                            SourceLabel = srcLabel
                        });
                    }
                }
                return list;
            }
            catch
            {
                return new List<PastGivenGroupFareRow>();
            }
        }

        private static string CleanTsv(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Replace("\t", " ").Replace("\r", " ").Replace("\n", " ").Trim();
        }

        // =====================================================================
        // 6. YIELD MANAGEMENT & EMSR GRUP ÜCRETİ ANALİZ MOTORU (189 KOLTUK + 1..3 SEVİYE + PEAK + MİL + VERGİ)
        // =====================================================================
        public static List<FareWizardAnalysisResult> AnalyzeRequests(
            List<AgencyFareRequestInput> requests,
            List<CompanyFlightMetricRow> pastFlights,
            List<CompanyFlightMetricRow> forwardFlights,
            List<PastGivenGroupFareRow> pastGivenFares,
            int aircraftCapacity = DefaultAircraftSeats,
            List<RoutePeakDateRule> peakRules = null,
            List<RouteTaxUsdEntry> taxEntries = null,
            ManualReferencePricingOptions manualRefOptions = null)
        {
            List<FareWizardAnalysisResult> results = new List<FareWizardAnalysisResult>();
            if (requests == null || requests.Count == 0)
                return results;

            int cap = aircraftCapacity > 0 ? aircraftCapacity : DefaultAircraftSeats;
            List<CompanyFlightMetricRow> safePast = pastFlights ?? new List<CompanyFlightMetricRow>();
            List<CompanyFlightMetricRow> safeForward = forwardFlights ?? new List<CompanyFlightMetricRow>();
            List<PastGivenGroupFareRow> safeGiven = pastGivenFares ?? new List<PastGivenGroupFareRow>();
            List<RoutePeakDateRule> activePeaks = peakRules ?? RouteMileageAndTaxManager.LoadRoutePeakRules();
            List<RouteTaxUsdEntry> activeTaxes = taxEntries ?? RouteMileageAndTaxManager.LoadRouteTaxesUsd();

            // Sadece henüz zenginleştirilmemiş satırlar varsa EnrichAndProratePoolFares çalıştır (210.000 satırı her seferinde tekrar taramayı önle)
            List<PastGivenGroupFareRow> unenriched = null;
            for (int i = 0; i < safeGiven.Count; i++)
            {
                PastGivenGroupFareRow g = safeGiven[i];
                if (g != null && (string.IsNullOrEmpty(g.GroupCategory) || g.RouteMiles <= 0))
                {
                    if (unenriched == null) unenriched = new List<PastGivenGroupFareRow>();
                    unenriched.Add(g);
                }
            }
            if (unenriched != null && unenriched.Count > 0)
            {
                EnrichAndProratePoolFares(unenriched, activeTaxes);
            }

            // O(N * M) doğrusal taramayı önlemek için uçuş ve ücret havuzlarını parkur (MarketSemiRoute) bazında O(1) sözlükte indeksle
            Dictionary<string, List<CompanyFlightMetricRow>> pastByRoute = new Dictionary<string, List<CompanyFlightMetricRow>>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < safePast.Count; i++)
            {
                CompanyFlightMetricRow r = safePast[i];
                if (r == null || string.IsNullOrEmpty(r.MarketSemiRoute)) continue;
                List<CompanyFlightMetricRow> bucket;
                if (!pastByRoute.TryGetValue(r.MarketSemiRoute, out bucket))
                {
                    bucket = new List<CompanyFlightMetricRow>();
                    pastByRoute[r.MarketSemiRoute] = bucket;
                }
                bucket.Add(r);
            }

            Dictionary<string, List<CompanyFlightMetricRow>> forwardByRoute = new Dictionary<string, List<CompanyFlightMetricRow>>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < safeForward.Count; i++)
            {
                CompanyFlightMetricRow r = safeForward[i];
                if (r == null || string.IsNullOrEmpty(r.MarketSemiRoute)) continue;
                List<CompanyFlightMetricRow> bucket;
                if (!forwardByRoute.TryGetValue(r.MarketSemiRoute, out bucket))
                {
                    bucket = new List<CompanyFlightMetricRow>();
                    forwardByRoute[r.MarketSemiRoute] = bucket;
                }
                bucket.Add(r);
            }

            Dictionary<string, List<PastGivenGroupFareRow>> givenByRoute = new Dictionary<string, List<PastGivenGroupFareRow>>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < safeGiven.Count; i++)
            {
                PastGivenGroupFareRow r = safeGiven[i];
                if (r == null || string.IsNullOrEmpty(r.MarketSemiRoute)) continue;
                List<PastGivenGroupFareRow> bucket;
                if (!givenByRoute.TryGetValue(r.MarketSemiRoute, out bucket))
                {
                    bucket = new List<PastGivenGroupFareRow>();
                    givenByRoute[r.MarketSemiRoute] = bucket;
                }
                bucket.Add(r);
            }

            List<CompanyFlightMetricRow> emptyFlights = new List<CompanyFlightMetricRow>(0);
            List<PastGivenGroupFareRow> emptyGiven = new List<PastGivenGroupFareRow>(0);

            foreach (AgencyFareRequestInput req in requests)
            {
                if (req == null) continue;
                string normRoute = NormalizeMarketSemiRoute(req.MarketSemiRoute);
                List<CompanyFlightMetricRow> routePast;
                if (!pastByRoute.TryGetValue(normRoute, out routePast))
                    routePast = emptyFlights;

                List<CompanyFlightMetricRow> routeFw;
                if (!forwardByRoute.TryGetValue(normRoute, out routeFw))
                    routeFw = emptyFlights;

                List<PastGivenGroupFareRow> routeGiven;
                if (!givenByRoute.TryGetValue(normRoute, out routeGiven))
                    routeGiven = emptyGiven;

                FareWizardAnalysisResult res = AnalyzeSingleRequest(req, routePast, routeFw, routeGiven, cap, activePeaks, activeTaxes, manualRefOptions);
                results.Add(res);
            }

            PopulateJourneyTotalBaseYrAndRefreshCommentaries(results);
            return results;
        }

        private static void PopulateJourneyTotalBaseYrAndRefreshCommentaries(List<FareWizardAnalysisResult> results)
        {
            if (results == null || results.Count == 0)
                return;

            var groups = results
                .Where(x => x != null)
                .GroupBy(x => x.JourneyGroupId > 0 ? x.JourneyGroupId : x.RowNumber)
                .ToList();

            foreach (var grp in groups)
            {
                List<FareWizardAnalysisResult> legs = grp.ToList();
                if (legs.Count == 0) continue;

                double jLow = Math.Round(legs.Sum(x => x.RecommendedLowBaseYr > 0 ? x.RecommendedLowBaseYr : x.PrimaryRecommendedBaseYr), 0, MidpointRounding.AwayFromZero);
                double jHigh = Math.Round(legs.Sum(x => x.RecommendedHighBaseYr > 0 ? x.RecommendedHighBaseYr : (x.Tier2Fare ?? x.PrimaryRecommendedBaseYr)), 0, MidpointRounding.AwayFromZero);
                double jPrimary = Math.Round(legs.Sum(x => x.PrimaryRecommendedBaseYr > 0 ? x.PrimaryRecommendedBaseYr : x.RecommendedLowBaseYr), 0, MidpointRounding.AwayFromZero);
                if (jHigh < jLow) jHigh = jLow;

                foreach (FareWizardAnalysisResult leg in legs)
                {
                    leg.JourneyLegCount = legs.Count;
                    leg.JourneyLowBaseYr = jLow;
                    leg.JourneyHighBaseYr = jHigh;
                    leg.JourneyPrimaryBaseYr = jPrimary;

                    if (leg.UsedManualReferenceAnchor && !string.IsNullOrWhiteSpace(leg.ManualReferenceMatchScope))
                    {
                        bool hasMultiTier = leg.ManualReferencePastHighJourney > leg.ManualReferencePastLowJourney + 2.0;
                        string pastTotalTxt = hasMultiTier
                            ? string.Format(CultureInfo.InvariantCulture, "{0:0}-{1:0} {2}", leg.ManualReferencePastLowJourney, leg.ManualReferencePastHighJourney, leg.Currency)
                            : string.Format(CultureInfo.InvariantCulture, "{0:0} {1}", leg.ManualReferencePastLowJourney, leg.Currency);
                        leg.ManualReferenceAnchorNote = string.Format(CultureInfo.InvariantCulture,
                            "{0} ({1} kayıt) | Geçmiş Toplam Base+YR: {2} ➔ ({3}) ➔ Önerilen Total Base+YR: {4:0}-{5:0} {6}",
                            leg.ManualReferenceMatchScope, leg.ManualReferenceMatchCount, pastTotalTxt,
                            leg.ManualReferenceYoYAppliedText, jLow, jHigh, leg.Currency);
                    }

                    leg.YieldCommentary = BuildDetailedYieldCommentary(leg);
                }
            }
        }

        public static FareWizardAnalysisResult AnalyzeSingleRequest(
            AgencyFareRequestInput req,
            List<CompanyFlightMetricRow> pastFlights,
            List<CompanyFlightMetricRow> forwardFlights,
            List<PastGivenGroupFareRow> pastGivenFares,
            int aircraftCapacity = DefaultAircraftSeats,
            List<RoutePeakDateRule> peakRules = null,
            List<RouteTaxUsdEntry> taxEntries = null,
            ManualReferencePricingOptions manualRefOptions = null)
        {
            int cap = aircraftCapacity > 0 ? aircraftCapacity : DefaultAircraftSeats;
            string route = NormalizeMarketSemiRoute(req.MarketSemiRoute);
            int reqPax = req.RequestedPax > 0 ? req.RequestedPax : 30;

            List<RoutePeakDateRule> activePeaks = peakRules ?? RouteMileageAndTaxManager.LoadRoutePeakRules();
            List<RouteTaxUsdEntry> activeTaxes = taxEntries ?? RouteMileageAndTaxManager.LoadRouteTaxesUsd();

            DateTime? reqDate = req.ParsedFlightDate;
            if (!reqDate.HasValue && !string.IsNullOrWhiteSpace(req.FlightDateText))
            {
                DateTime tmp;
                if (TryParseFlexibleDate(req.FlightDateText, out tmp))
                    reqDate = tmp;
            }

            int reqYear, reqMonth;
            string reqYm = NormalizeFlightYm(req.FlightYm, reqDate, out reqYear, out reqMonth);
            int reqDay = reqDate.HasValue ? reqDate.Value.Day : 0;

            int routeMiles = RouteMileageAndTaxManager.GetRouteMiles(route);
            double routeTaxUsd = Math.Round(RouteMileageAndTaxManager.GetTaxUsdForRoute(route, activeTaxes), 2);

            string peakReason;
            RoutePeakDateRule matchedPeakRule;
            bool isPeak = RouteMileageAndTaxManager.MatchRoutePeak(route, reqDate, activePeaks, out peakReason, out matchedPeakRule);

            // Ramazan & Kurban Bayramı Hareketi Otomatik Algılama ve Tahmin Notu
            ReligiousHolidayPeriod matchedHolidayPeriod;
            string holidayPredictionNote;
            int offsetDaysFromArife;
            bool isReligiousHoliday = RouteMileageAndTaxManager.DetectReligiousHolidayMovement(
                reqDate, out matchedHolidayPeriod, out holidayPredictionNote, out offsetDaysFromArife);

            if (isReligiousHoliday && matchedHolidayPeriod != null)
            {
                isPeak = true;
                string shortPredictionTag = string.Equals(matchedHolidayPeriod.HolidayCode, "RAMAZAN", StringComparison.OrdinalIgnoreCase)
                    ? "(Acente Ramazan Bayramını talep ediyor)"
                    : "(Acente Kurban Bayramını talep ediyor)";
                if (string.IsNullOrWhiteSpace(peakReason))
                    peakReason = matchedHolidayPeriod.DisplayName + " " + shortPredictionTag;
                else if (peakReason.IndexOf("talep ediyor", StringComparison.OrdinalIgnoreCase) < 0)
                    peakReason = peakReason + " | " + shortPredictionTag;
            }

            string reqDowName = reqDate.HasValue ? RouteMileageAndTaxManager.GetTurkishDayOfWeekName(reqDate.Value.DayOfWeek) : "-";

            FareWizardAnalysisResult res = new FareWizardAnalysisResult
            {
                RowNumber = req.RowNumber,
                SourceExcelRowIndex = req.SourceExcelRowIndex > 0 ? req.SourceExcelRowIndex : req.RowNumber,
                JourneyGroupId = req.JourneyGroupId > 0 ? req.JourneyGroupId : req.RowNumber,
                LegDirection = !string.IsNullOrWhiteSpace(req.LegDirection) ? req.LegDirection : "Tek Yön",
                FullJourneyRoutes = !string.IsNullOrWhiteSpace(req.FullJourneyRoutes) ? req.FullJourneyRoutes : route,
                RefNo = req.RefNo ?? "",
                AgencyName = req.AgencyName ?? "Acente Talebi",
                MarketSemiRoute = route,
                FlightDateText = reqDate.HasValue ? reqDate.Value.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : (req.FlightDateText ?? "-"),
                ParsedFlightDate = reqDate,
                FlightYm = reqYm,
                RequestedPax = reqPax,
                AircraftCapacity = cap,
                Currency = !string.IsNullOrWhiteSpace(req.TargetCurrency) ? req.TargetCurrency : "USD",
                RouteMiles = routeMiles,
                RouteTaxUsd = routeTaxUsd,
                IsPeakDate = isPeak,
                PeakReason = isPeak ? peakReason : "",
                PeakBadgeText = isPeak ? ("🔥 PEAK: " + peakReason) : "Normal Sezon",
                RequestedDayOfWeekName = reqDowName,
                IsReligiousHolidayRequest = isReligiousHoliday,
                ReligiousHolidayCode = isReligiousHoliday && matchedHolidayPeriod != null ? matchedHolidayPeriod.HolidayCode : "",
                ReligiousHolidayName = isReligiousHoliday && matchedHolidayPeriod != null ? matchedHolidayPeriod.DisplayName : "",
                HolidayMovementPredictionNote = isReligiousHoliday ? holidayPredictionNote : ""
            };

            List<ReligiousHolidayPeriod> pastHolidayPeriods = new List<ReligiousHolidayPeriod>();
            if (isReligiousHoliday && matchedHolidayPeriod != null)
            {
                int targetLookupYear = reqYear > 0 ? reqYear : (reqDate.HasValue ? reqDate.Value.Year : DateTime.Today.Year);
                pastHolidayPeriods = RouteMileageAndTaxManager.GetPastReligiousHolidayPeriods(matchedHolidayPeriod.HolidayCode, targetLookupYear);
                if (pastHolidayPeriods.Count > 0)
                {
                    res.ShiftedPastHolidayWindowText = string.Join(" | ",
                        pastHolidayPeriods.Take(3)
                            .Select(p => string.Format(CultureInfo.InvariantCulture, "{0} ({1:dd/MM/yyyy}-{2:dd/MM/yyyy})", p.DisplayName, p.WaveStart, p.WaveEnd))
                            .ToArray());
                }
            }
            else if (reqDate.HasValue)
            {
                // Talep edilen tarih Ramazan/Kurban Bayramı DEĞİLSE ama geçen sene aynı miladi takvim günü bayrama denk geliyorsa uyarı üret ve ayır
                ReligiousHolidayPeriod prevYearCalHoliday;
                DateTime prevCalDate = reqDate.Value.AddYears(-1);
                if (RouteMileageAndTaxManager.IsDateInReligiousHolidayWave(prevCalDate, out prevYearCalHoliday) && prevYearCalHoliday != null)
                {
                    res.PastCalendarDateWasHolidayWarning = true;
                    res.PastCalendarDateHolidayWarningText = string.Format(
                        CultureInfo.InvariantCulture,
                        "⚠ DİKKAT: Talep edilen {0:dd/MM/yyyy} tarihi bayram değildir ancak geçen sene aynı miladi tarih ({1:dd/MM/yyyy}) {2} ({3}) dönemine denk geliyordu! Yanıltmaması için geçen seneki bayram kayıtları normal gün ortalamasından ayrıştırıldı.",
                        reqDate.Value, prevCalDate, prevYearCalHoliday.DisplayName, prevYearCalHoliday.FormattedWaveRange);
                }
            }

            // 1. İlgili Parkurdaki Geçmiş ve İleri Tarihli Uçuşları Filtrele
            List<CompanyFlightMetricRow> allRoutePastRaw = (pastFlights ?? new List<CompanyFlightMetricRow>())
                .Where(x => x != null && string.Equals(x.MarketSemiRoute, route, StringComparison.OrdinalIgnoreCase))
                .ToList();

            List<CompanyFlightMetricRow> routeForward = (forwardFlights ?? new List<CompanyFlightMetricRow>())
                .Where(x => x != null && string.Equals(x.MarketSemiRoute, route, StringComparison.OrdinalIgnoreCase))
                .ToList();

            // Eğer tek bir birleşik PivotTable raporu (hem 2025 hem 2026 içeren) sadece Geçmiş Rapor'a yüklendiyse:
            // Talep yılından önceki yılları (Year < reqYear) geçmiş referans olarak ayır, talep yılındaki satırları ise ileri tarihli havuz boşsa oraya aktar
            List<CompanyFlightMetricRow> routePast = allRoutePastRaw;
            if (reqYear > 0 && allRoutePastRaw.Count > 0)
            {
                List<CompanyFlightMetricRow> priorYearsOnly = allRoutePastRaw
                    .Where(x => x.Year > 0 && x.Year < reqYear && (x.LoadFactorPct > 0 || x.UnitRev > 0))
                    .ToList();
                if (priorYearsOnly.Count > 0)
                {
                    routePast = priorYearsOnly;
                    if (routeForward.Count == 0)
                    {
                        routeForward = allRoutePastRaw.Where(x => x.Year >= reqYear).ToList();
                    }
                }
            }

            // Eğer Geçmiş Rapor hiç yüklenmediyse ama İleri Tarihli PivotTable raporunda LF_L ve UNIT_REV_L (Geçen Yıl) sütunları varsa,
            // onları otomatik olarak geçmiş yıl veri havuzuna dönüştür
            if (routePast.Count == 0 && routeForward.Count > 0)
            {
                foreach (CompanyFlightMetricRow fwRow in routeForward)
                {
                    if (fwRow.LfLastYearPct > 0 || fwRow.UnitRevLastYear > 0)
                    {
                        DateTime? lyDate = fwRow.ParsedDate.HasValue ? (DateTime?)fwRow.ParsedDate.Value.AddYears(-1) : null;
                        int lyY = fwRow.Year > 0 ? fwRow.Year - 1 : 0;
                        string lyYm = (lyY > 0 && fwRow.Month > 0)
                            ? string.Format(CultureInfo.InvariantCulture, "{0:D4}-{1:D2}", lyY, fwRow.Month)
                            : fwRow.FlightYm;
                        int lyCap = fwRow.CapLastYear >= 25 ? fwRow.CapLastYear : fwRow.Capacity;
                        int lyCyc = Math.Max(1, fwRow.CycleLastYear > 0 ? fwRow.CycleLastYear : fwRow.CycleCount);
                        routePast.Add(new CompanyFlightMetricRow
                        {
                            MarketSemiRoute = fwRow.MarketSemiRoute,
                            Origin = fwRow.Origin,
                            Destination = fwRow.Destination,
                            FlightYm = lyYm,
                            FlightYmd = lyDate.HasValue ? lyDate.Value.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : (fwRow.FlightYmd + " (LF_L)"),
                            ParsedDate = lyDate,
                            Year = lyY,
                            Month = fwRow.Month,
                            Day = fwRow.Day,
                            LoadFactorPct = fwRow.LfLastYearPct,
                            UnitRev = fwRow.UnitRevLastYear,
                            SoldPax = fwRow.PaxLastYear,
                            CycleCount = lyCyc,
                            RawCycleCount = lyCyc,
                            RawTotalCap = fwRow.RawCapLastYear > 0 ? fwRow.RawCapLastYear : (lyCap * lyCyc),
                            HasExplicitCapacity = fwRow.CapLastYear >= 25 || fwRow.HasExplicitCapacity,
                            Capacity = lyCap,
                            Currency = fwRow.Currency,
                            SourceDataset = "PAST_FROM_L"
                        });
                    }
                }
            }

            // 1A. Geçmiş Gün Bazlı (FLIGHT_YMD) Eşleşme: Geçen sene aynı gün/ay (Month == reqMonth && Day == reqDay) + CAP/CYCLE Gerçek Kapasite
            // Not: Eğer talep normal bir günse ama geçen sene o miladi tarih Ramazan/Kurban Bayramı idiyse, yanıltmaması için bayram dışı kayıtları tercih et
            if (reqMonth > 0 && reqDay > 0 && routePast.Count > 0)
            {
                List<CompanyFlightMetricRow> candidatePastForDaily = routePast;
                if (!res.IsReligiousHolidayRequest)
                {
                    ReligiousHolidayPeriod dummyHol;
                    List<CompanyFlightMetricRow> nonHolidayPast = routePast
                        .Where(x => !x.ParsedDate.HasValue || !RouteMileageAndTaxManager.IsDateInReligiousHolidayWave(x.ParsedDate.Value, out dummyHol))
                        .ToList();
                    if (nonHolidayPast.Count > 0)
                        candidatePastForDaily = nonHolidayPast;
                }

                List<CompanyFlightMetricRow> exactDayMatches = candidatePastForDaily
                    .Where(x => x.ParsedDate.HasValue && x.Month == reqMonth && x.Day == reqDay && (x.LoadFactorPct > 0 || x.UnitRev > 0))
                    .OrderByDescending(x => x.Year)
                    .ToList();

                if (exactDayMatches.Count > 0)
                {
                    int targetPastYear = exactDayMatches[0].Year;
                    var sameYearExact = exactDayMatches.Where(x => x.Year == targetPastYear).ToList();
                    double rawDayCap, rawDayCyc;
                    int pastDayRealCap = ComputeRealCapacityFromFlightRows(sameYearExact, cap, out rawDayCap, out rawDayCyc);
                    res.PastRealCapacity = pastDayRealCap;
                    res.PastRawCap = rawDayCap;
                    res.PastRawCycle = rawDayCyc;
                    res.HasPastDailyMatch = true;
                    res.PastDailyMatchType = "Geçen Sene Tam Aynı Gün";
                    res.PastDailyMatchedDateText = sameYearExact[0].FlightYmd;
                    res.PastDailyLfPct = Math.Round(sameYearExact.Average(x => x.LoadFactorPct), 0, MidpointRounding.AwayFromZero);
                    res.PastDailyUnitRev = Math.Round(sameYearExact.Average(x => x.UnitRev), 0, MidpointRounding.AwayFromZero);
                    res.PastDailySoldSeats = (int)Math.Round(pastDayRealCap * (res.PastDailyLfPct / 100.0), MidpointRounding.AwayFromZero);
                    res.PastDailyIdleSeats = Math.Max(0, pastDayRealCap - res.PastDailySoldSeats);
                    if (!string.IsNullOrWhiteSpace(sameYearExact[0].Currency))
                        res.Currency = sameYearExact[0].Currency;
                }
                else
                {
                    List<CompanyFlightMetricRow> nearDayMatches = candidatePastForDaily
                        .Where(x => x.ParsedDate.HasValue && x.Month == reqMonth && Math.Abs(x.Day - reqDay) <= 3 && (x.LoadFactorPct > 0 || x.UnitRev > 0))
                        .OrderBy(x => Math.Abs(x.Day - reqDay))
                        .ThenByDescending(x => x.Year)
                        .ToList();

                    if (nearDayMatches.Count > 0)
                    {
                        double rawNearCap, rawNearCyc;
                        int pastNearRealCap = ComputeRealCapacityFromFlightRows(nearDayMatches, cap, out rawNearCap, out rawNearCyc);
                        res.PastRealCapacity = pastNearRealCap;
                        res.PastRawCap = rawNearCap;
                        res.PastRawCycle = rawNearCyc;
                        res.HasPastDailyMatch = true;
                        res.PastDailyMatchType = "Geçen Sene Yakın Gün (±3g)";
                        res.PastDailyMatchedDateText = nearDayMatches[0].FlightYmd + " (±3g)";
                        res.PastDailyLfPct = Math.Round(nearDayMatches.Average(x => x.LoadFactorPct), 0, MidpointRounding.AwayFromZero);
                        res.PastDailyUnitRev = Math.Round(nearDayMatches.Average(x => x.UnitRev), 0, MidpointRounding.AwayFromZero);
                        res.PastDailySoldSeats = (int)Math.Round(pastNearRealCap * (res.PastDailyLfPct / 100.0), MidpointRounding.AwayFromZero);
                        res.PastDailyIdleSeats = Math.Max(0, pastNearRealCap - res.PastDailySoldSeats);
                    }
                }
            }

            // 1B. Geçen Sene Aynı Haftanın Günü (DOW - Day of Week) Uçuş Analizi (-364 gün / 52 hafta öncesi & aynı DOW ±14 gün)
            if (reqDate.HasValue)
            {
                DayOfWeek reqDow = reqDate.Value.DayOfWeek;
                DateTime equivPrevDowDate = reqDate.Value.AddDays(-364); // 52 hafta öncesi = geçen sene tam aynı haftanın günü
                res.PastDowEquivalentDateText = string.Format(CultureInfo.InvariantCulture, "{0:dd/MM/yyyy} ({1})", equivPrevDowDate, reqDowName);

                if (routePast.Count > 0)
                {
                    ReligiousHolidayPeriod dummyHolDow;
                    List<CompanyFlightMetricRow> dowFlights = routePast
                        .Where(x => x.ParsedDate.HasValue &&
                                    x.ParsedDate.Value.DayOfWeek == reqDow &&
                                    (x.LoadFactorPct > 0 || x.UnitRev > 0) &&
                                    (Math.Abs((x.ParsedDate.Value.Date - equivPrevDowDate.Date).TotalDays) <= 14 || x.Month == reqMonth) &&
                                    (res.IsReligiousHolidayRequest || !RouteMileageAndTaxManager.IsDateInReligiousHolidayWave(x.ParsedDate.Value, out dummyHolDow)))
                        .OrderBy(x => Math.Abs((x.ParsedDate.Value.Date - equivPrevDowDate.Date).TotalDays))
                        .ThenByDescending(x => x.Year)
                        .Take(4)
                        .ToList();

                    if (dowFlights.Count > 0)
                    {
                        double rawDowCap, rawDowCyc;
                        int dowRealCap = ComputeRealCapacityFromFlightRows(dowFlights, res.PastRealCapacity > 0 ? res.PastRealCapacity : cap, out rawDowCap, out rawDowCyc);
                        if (res.PastRealCapacity <= 0)
                        {
                            res.PastRealCapacity = dowRealCap;
                            res.PastRawCap = rawDowCap;
                            res.PastRawCycle = rawDowCyc;
                        }
                        res.HasPastDowFlightMatch = true;
                        res.PastDowFlightLfPct = Math.Round(dowFlights.Average(x => x.LoadFactorPct), 0, MidpointRounding.AwayFromZero);
                        res.PastDowFlightUnitRev = Math.Round(dowFlights.Average(x => x.UnitRev), 0, MidpointRounding.AwayFromZero);
                        int dowSold = (int)Math.Round(dowRealCap * (res.PastDowFlightLfPct / 100.0), MidpointRounding.AwayFromZero);
                        res.PastDowFlightIdleSeats = Math.Max(0, dowRealCap - dowSold);
                        res.PastDowEquivalentDateText = string.Format(
                            CultureInfo.InvariantCulture,
                            "{0} ({1}, {2} sefer ort.)",
                            dowFlights[0].FlightYmd, reqDowName, dowFlights.Count);
                    }
                }
            }

            // 1C. Ramazan & Kurban Bayramı Kaydırılmış Geçmiş Yıl Uçuş Eşleşmesi (Geçmiş Yılların Gerçek Bayram Tarihleri)
            if (res.IsReligiousHolidayRequest && pastHolidayPeriods.Count > 0 && routePast.Count > 0)
            {
                List<CompanyFlightMetricRow> pastHolidayFlights = new List<CompanyFlightMetricRow>();
                foreach (CompanyFlightMetricRow pf in routePast)
                {
                    if (!pf.ParsedDate.HasValue || (pf.LoadFactorPct <= 0 && pf.UnitRev <= 0))
                        continue;
                    DateTime dt = pf.ParsedDate.Value.Date;
                    foreach (ReligiousHolidayPeriod hp in pastHolidayPeriods)
                    {
                        if (dt >= hp.WaveStart.Date && dt <= hp.WaveEnd.Date)
                        {
                            pastHolidayFlights.Add(pf);
                            break;
                        }
                    }
                }

                if (pastHolidayFlights.Count > 0)
                {
                    double rawHolCap, rawHolCyc;
                    int holRealCap = ComputeRealCapacityFromFlightRows(pastHolidayFlights, res.PastRealCapacity > 0 ? res.PastRealCapacity : cap, out rawHolCap, out rawHolCyc);
                    res.PastRealCapacity = holRealCap;
                    res.PastRawCap = rawHolCap;
                    res.PastRawCycle = rawHolCyc;
                    res.HasPastHolidayFlightMatch = true;
                    res.PastHolidayAvgLfPct = Math.Round(pastHolidayFlights.Average(x => x.LoadFactorPct), 0, MidpointRounding.AwayFromZero);
                    res.PastHolidayAvgUnitRev = Math.Round(pastHolidayFlights.Average(x => x.UnitRev), 0, MidpointRounding.AwayFromZero);
                    int holSold = (int)Math.Round(holRealCap * (res.PastHolidayAvgLfPct / 100.0), MidpointRounding.AwayFromZero);
                    res.PastHolidayIdleSeats = Math.Max(0, holRealCap - holSold);
                }
            }

            // 1D. Geçmiş Ay Bazlı (FLIGHT_YM) Ortalama Eşleşmesi + CAP/CYCLE Gerçek Kapasite
            if (routePast.Count > 0)
            {
                List<CompanyFlightMetricRow> monthMatches = reqMonth > 0
                    ? routePast.Where(x => x.Month == reqMonth && (x.LoadFactorPct > 0 || x.UnitRev > 0)).ToList()
                    : routePast.Where(x => x.LoadFactorPct > 0 || x.UnitRev > 0).ToList();

                if (monthMatches.Count == 0)
                    monthMatches = routePast.Where(x => x.LoadFactorPct > 0 || x.UnitRev > 0).ToList();

                if (monthMatches.Count > 0)
                {
                    double rawMonCap, rawMonCyc;
                    int monRealCap = ComputeRealCapacityFromFlightRows(monthMatches, res.PastRealCapacity > 0 ? res.PastRealCapacity : cap, out rawMonCap, out rawMonCyc);
                    if (res.PastRealCapacity <= 0)
                    {
                        res.PastRealCapacity = monRealCap;
                        res.PastRawCap = rawMonCap;
                        res.PastRawCycle = rawMonCyc;
                    }
                    res.HasPastMonthlyMatch = true;
                    res.PastMonthlySampleCount = monthMatches.Count;
                    res.PastMonthlyTotalCycle = Math.Max(monthMatches.Count, (int)Math.Round(rawMonCyc > 0 ? rawMonCyc : monthMatches.Sum(x => Math.Max(1, x.CycleCount)), MidpointRounding.AwayFromZero));
                    res.PastMonthlyRealCapacity = monRealCap;
                    List<string> distinctPastYms = monthMatches
                        .Select(x => x.FlightYm)
                        .Where(s => !string.IsNullOrWhiteSpace(s))
                        .Distinct(StringComparer.OrdinalIgnoreCase)
                        .OrderBy(s => s)
                        .ToList();
                    res.PastMonthlyMatchedYm = distinctPastYms.Count > 1
                        ? (distinctPastYms[0] + ".." + distinctPastYms[distinctPastYms.Count - 1])
                        : (distinctPastYms.Count == 1 ? distinctPastYms[0] : monthMatches[0].FlightYm);
                    res.PastMonthlyAvgLfPct = Math.Round(monthMatches.Average(x => x.LoadFactorPct), 0, MidpointRounding.AwayFromZero);
                    res.PastMonthlyMinLfPct = Math.Round(monthMatches.Min(x => x.LoadFactorPct), 0, MidpointRounding.AwayFromZero);
                    res.PastMonthlyMaxLfPct = Math.Round(monthMatches.Max(x => x.LoadFactorPct), 0, MidpointRounding.AwayFromZero);
                    res.PastMonthlyAvgUnitRev = Math.Round(monthMatches.Average(x => x.UnitRev), 0, MidpointRounding.AwayFromZero);
                    res.PastMonthlyMinUnitRev = Math.Round(monthMatches.Min(x => x.UnitRev), 0, MidpointRounding.AwayFromZero);
                    res.PastMonthlyMaxUnitRev = Math.Round(monthMatches.Max(x => x.UnitRev), 0, MidpointRounding.AwayFromZero);
                    int mSold = (int)Math.Round(monRealCap * (res.PastMonthlyAvgLfPct / 100.0), MidpointRounding.AwayFromZero);
                    res.PastMonthlySoldSeats = mSold;
                    res.PastMonthlyIdleSeats = Math.Max(0, monRealCap - mSold);
                }
            }

            // 2. İleri Tarihli (Forward) Uçuş Verilerini Eşleştir + Kapasite / Konma Gerçek Kapasite Hesabı
            if (reqDate.HasValue && routeForward.Count > 0)
            {
                List<CompanyFlightMetricRow> fwExact = routeForward
                    .Where(x => x.ParsedDate.HasValue && x.ParsedDate.Value.Date == reqDate.Value.Date)
                    .ToList();

                if (fwExact.Count == 0 && reqMonth > 0 && reqDay > 0)
                {
                    fwExact = routeForward
                        .Where(x => x.ParsedDate.HasValue && x.Month == reqMonth && x.Day == reqDay)
                        .ToList();
                }

                if (fwExact.Count > 0)
                {
                    double rawFwDayCap, rawFwDayCyc;
                    int fwDayRealCap = ComputeRealCapacityFromFlightRows(fwExact, res.PastRealCapacity > 0 ? res.PastRealCapacity : cap, out rawFwDayCap, out rawFwDayCyc);
                    res.ForwardRealCapacity = fwDayRealCap;
                    res.ForwardRawCap = rawFwDayCap;
                    res.ForwardRawCycle = rawFwDayCyc;
                    res.HasForwardDailyMatch = true;
                    res.ForwardDailyLfPct = Math.Round(fwExact.Average(x => x.LoadFactorPct), 0, MidpointRounding.AwayFromZero);
                    res.ForwardDailyUnitRev = Math.Round(fwExact.Average(x => x.UnitRev), 0, MidpointRounding.AwayFromZero);
                    res.ForwardDailySoldSeats = (int)Math.Round(fwDayRealCap * (res.ForwardDailyLfPct / 100.0), MidpointRounding.AwayFromZero);
                    res.ForwardDailyRemainingSeats = Math.Max(0, fwDayRealCap - res.ForwardDailySoldSeats);
                }
            }

            if (routeForward.Count > 0)
            {
                List<CompanyFlightMetricRow> fwMonth = reqMonth > 0
                    ? routeForward.Where(x => x.Month == reqMonth && (x.LoadFactorPct > 0 || x.UnitRev > 0 || x.Capacity > 0)).ToList()
                    : routeForward.Where(x => x.LoadFactorPct > 0 || x.UnitRev > 0 || x.Capacity > 0).ToList();

                bool isFallbackFwMonth = false;
                if (fwMonth.Count == 0)
                {
                    fwMonth = routeForward.Where(x => x.LoadFactorPct > 0 || x.UnitRev > 0 || x.Capacity > 0).ToList();
                    isFallbackFwMonth = fwMonth.Count > 0;
                }

                if (fwMonth.Count > 0)
                {
                    double rawFwMonCap, rawFwMonCyc;
                    int fwMonRealCap = ComputeRealCapacityFromFlightRows(fwMonth, res.ForwardRealCapacity > 0 ? res.ForwardRealCapacity : (res.PastRealCapacity > 0 ? res.PastRealCapacity : cap), out rawFwMonCap, out rawFwMonCyc);
                    if (res.ForwardRealCapacity <= 0)
                    {
                        res.ForwardRealCapacity = fwMonRealCap;
                        res.ForwardRawCap = rawFwMonCap;
                        res.ForwardRawCycle = rawFwMonCyc;
                    }
                    res.HasForwardMonthlyMatch = true;
                    res.ForwardMonthlySampleCount = fwMonth.Count;
                    res.ForwardMonthlyTotalCycle = Math.Max(fwMonth.Count, (int)Math.Round(rawFwMonCyc > 0 ? rawFwMonCyc : fwMonth.Sum(x => Math.Max(1, x.CycleCount)), MidpointRounding.AwayFromZero));
                    res.ForwardMonthlyRealCapacity = fwMonRealCap;
                    List<string> distinctFwYms = fwMonth
                        .Select(x => x.FlightYm)
                        .Where(s => !string.IsNullOrWhiteSpace(s))
                        .Distinct(StringComparer.OrdinalIgnoreCase)
                        .OrderBy(s => s)
                        .ToList();
                    string fwYmLabel = distinctFwYms.Count > 1
                        ? (distinctFwYms[0] + ".." + distinctFwYms[distinctFwYms.Count - 1])
                        : (distinctFwYms.Count == 1 ? distinctFwYms[0] : (fwMonth[0].FlightYm ?? "-"));
                    res.ForwardMonthlyMatchedYm = isFallbackFwMonth ? (fwYmLabel + " (Yüklü İleri Dönem)") : fwYmLabel;
                    res.ForwardMonthlyAvgLfPct = Math.Round(fwMonth.Average(x => x.LoadFactorPct), 0, MidpointRounding.AwayFromZero);
                    res.ForwardMonthlyMinLfPct = Math.Round(fwMonth.Min(x => x.LoadFactorPct), 0, MidpointRounding.AwayFromZero);
                    res.ForwardMonthlyMaxLfPct = Math.Round(fwMonth.Max(x => x.LoadFactorPct), 0, MidpointRounding.AwayFromZero);
                    res.ForwardMonthlyAvgUnitRev = Math.Round(fwMonth.Average(x => x.UnitRev), 0, MidpointRounding.AwayFromZero);
                    List<double> nonZeroFwRevs = fwMonth.Where(x => x.UnitRev > 0).Select(x => x.UnitRev).ToList();
                    res.ForwardMonthlyMinUnitRev = nonZeroFwRevs.Count > 0 ? Math.Round(nonZeroFwRevs.Min(), 0, MidpointRounding.AwayFromZero) : Math.Round(fwMonth.Min(x => x.UnitRev), 0, MidpointRounding.AwayFromZero);
                    res.ForwardMonthlyMaxUnitRev = nonZeroFwRevs.Count > 0 ? Math.Round(nonZeroFwRevs.Max(), 0, MidpointRounding.AwayFromZero) : Math.Round(fwMonth.Max(x => x.UnitRev), 0, MidpointRounding.AwayFromZero);
                    int fwMSold = (int)Math.Round(fwMonRealCap * (res.ForwardMonthlyAvgLfPct / 100.0), MidpointRounding.AwayFromZero);
                    res.ForwardMonthlySoldSeats = fwMSold;
                    res.ForwardMonthlyRemainingSeats = Math.Max(0, fwMonRealCap - fwMSold);
                    double fwGrpShare = fwMonRealCap > 0 ? (reqPax * 100.0) / fwMonRealCap : 0.0;
                    res.ForwardMonthlyPostGroupLfPct = Math.Min(100.0, Math.Round(res.ForwardMonthlyAvgLfPct + fwGrpShare, 0, MidpointRounding.AwayFromZero));
                }
            }

            // 3. Grup Ücretleri Havuzu Eşleşmesi (Tüm Parkurlar + Seri/Hac-Umre/Münferit + Aynı Takvim Günü + Aynı DOW + Kaydırılmış Ramazan/Kurban Bayramı)
            List<PastGivenGroupFareRow> routeGiven = (pastGivenFares ?? new List<PastGivenGroupFareRow>())
                .Where(x => x != null && string.Equals(x.MarketSemiRoute, route, StringComparison.OrdinalIgnoreCase) && (x.GivenUnitFare > 0 || x.NetBaseYrUnitFare > 0))
                .ToList();

            if (routeGiven.Count > 0)
            {
                // Her satırın eksik alanlarını hızlıca tamamla
                foreach (PastGivenGroupFareRow g in routeGiven)
                {
                    if (string.IsNullOrWhiteSpace(g.FullRequestRoutes))
                        g.FullRequestRoutes = g.MarketSemiRoute;
                    if (string.IsNullOrWhiteSpace(g.GroupCategory))
                        g.GroupCategory = RouteMileageAndTaxManager.ClassifyGroupCategoryByClass(g.ResClass);
                    if (g.RouteMiles <= 0)
                        g.RouteMiles = routeMiles;
                    if (g.Year <= 0 && g.ParsedFlightDate.HasValue)
                        g.Year = g.ParsedFlightDate.Value.Year;
                    double tUsd = g.TaxUsd > 0 ? g.TaxUsd : routeTaxUsd;
                    g.TaxUsd = Math.Round(tUsd, 2);
                    if (g.IsFareNetBaseYr && g.NetBaseYrUnitFare > 0.0)
                    {
                        g.GrossTotalUnitFare = Math.Round(g.NetBaseYrUnitFare + g.TaxUsd, 2);
                        g.GivenUnitFare = g.GrossTotalUnitFare;
                    }
                    else
                    {
                        if (g.GrossTotalUnitFare <= 0)
                            g.GrossTotalUnitFare = g.GivenUnitFare;
                        g.NetBaseYrUnitFare = Math.Max(0.0, Math.Round(g.GrossTotalUnitFare - g.TaxUsd, 2));
                    }
                }

                int pivotYear = reqYear > 0 ? reqYear : DateTime.Today.Year;

                // 3A. Geçen Sene Aynı Haftanın Günü (DOW) Verilen Talepler (Sömestr / Hafta Sonu Kaymaları İçin Kritik)
                if (reqDate.HasValue)
                {
                    DayOfWeek reqDow = reqDate.Value.DayOfWeek;
                    DateTime equivPrevDow = reqDate.Value.AddDays(-364);
                    ReligiousHolidayPeriod dummyHolGivenDow;

                    List<PastGivenGroupFareRow> dowGivenMatches = routeGiven
                        .Where(x => x.ParsedFlightDate.HasValue &&
                                    x.ParsedFlightDate.Value.DayOfWeek == reqDow &&
                                    x.ParsedFlightDate.Value.Date != reqDate.Value.Date &&
                                    (x.ParsedFlightDate.Value.Year < pivotYear || x.ParsedFlightDate.Value.Date < reqDate.Value.AddDays(-60)) &&
                                    (Math.Abs((x.ParsedFlightDate.Value.Date - equivPrevDow.Date).TotalDays) <= 21 || x.Month == reqMonth) &&
                                    (res.IsReligiousHolidayRequest || !RouteMileageAndTaxManager.IsDateInReligiousHolidayWave(x.ParsedFlightDate.Value, out dummyHolGivenDow)))
                        .OrderBy(x => Math.Abs((x.ParsedFlightDate.Value.Date - equivPrevDow.Date).TotalDays))
                        .ThenByDescending(x => x.Year)
                        .ThenByDescending(x => x.PaxCount)
                        .ToList();

                    res.PastDowGivenFaresCount = dowGivenMatches.Count;
                    res.MatchedPastDowGivenFares = dowGivenMatches.Take(15).ToList();

                    if (dowGivenMatches.Count > 0)
                    {
                        double dowAvgGross = Math.Round(dowGivenMatches.Average(x => x.GrossTotalUnitFare), 0, MidpointRounding.AwayFromZero);
                        double dowAvgNet = Math.Round(dowGivenMatches.Average(x => x.NetBaseYrUnitFare), 0, MidpointRounding.AwayFromZero);
                        res.PastDowGivenAvgFare = dowAvgGross;
                        res.PastDowGivenAvgNetBaseYr = dowAvgNet;

                        List<string> dowTags = new List<string>();
                        foreach (PastGivenGroupFareRow dg in dowGivenMatches.Take(4))
                        {
                            dowTags.Add(FormatPoolRowCompactTagWithDow(dg));
                        }
                        res.PastDowGivenFaresSummary = string.Format(
                            CultureInfo.InvariantCulture,
                            "📅 Aynı Gün ({0}, {1} talep | Ort.Toplam:{2:0}$ ➔ Base+YR:{3:0}$): {4}",
                            reqDowName, dowGivenMatches.Count, dowAvgGross, dowAvgNet, string.Join(" | ", dowTags.ToArray()));
                    }
                    else
                    {
                        res.PastDowGivenFaresSummary = string.Format(
                            CultureInfo.InvariantCulture,
                            "Geçen sene aynı dönemde {0} günü verilen grup kaydı yok (Karşılaştırma Tarihi: {1})",
                            reqDowName, res.PastDowEquivalentDateText);
                    }
                }

                // 3B. Ramazan & Kurban Bayramı Kaydırılmış Geçmiş Yıl Verilen Ücretler Eşleşmesi (2024, 2025, 2026 gerçek bayram dönemleri)
                if (res.IsReligiousHolidayRequest && pastHolidayPeriods.Count > 0)
                {
                    List<PastGivenGroupFareRow> holidayGivenMatches = new List<PastGivenGroupFareRow>();
                    foreach (PastGivenGroupFareRow g in routeGiven)
                    {
                        if (!g.ParsedFlightDate.HasValue) continue;
                        DateTime gDt = g.ParsedFlightDate.Value.Date;
                        foreach (ReligiousHolidayPeriod hp in pastHolidayPeriods)
                        {
                            if (gDt >= hp.WaveStart.Date && gDt <= hp.WaveEnd.Date)
                            {
                                holidayGivenMatches.Add(g);
                                break;
                            }
                        }
                    }

                    holidayGivenMatches = holidayGivenMatches
                        .OrderByDescending(x => x.Year)
                        .ThenByDescending(x => x.PaxCount)
                        .ToList();

                    res.PastHolidayGivenFaresCount = holidayGivenMatches.Count;
                    res.MatchedPastHolidayGivenFares = holidayGivenMatches.Take(15).ToList();

                    if (holidayGivenMatches.Count > 0)
                    {
                        double holAvgGross = Math.Round(holidayGivenMatches.Average(x => x.GrossTotalUnitFare), 0, MidpointRounding.AwayFromZero);
                        double holAvgNet = Math.Round(holidayGivenMatches.Average(x => x.NetBaseYrUnitFare), 0, MidpointRounding.AwayFromZero);
                        res.PastHolidayGivenAvgFare = holAvgGross;
                        res.PastHolidayGivenAvgNetBaseYr = holAvgNet;

                        List<string> holTags = new List<string>();
                        foreach (PastGivenGroupFareRow hg in holidayGivenMatches.Take(4))
                        {
                            holTags.Add(FormatPoolRowCompactTagWithDow(hg));
                        }
                        res.PastHolidayGivenFaresSummary = string.Format(
                            CultureInfo.InvariantCulture,
                            "{0} — Geçmiş Bayramlarda Verilen ({1} talep | Ort.Toplam:{2:0}$ ➔ Base+YR:{3:0}$): {4}",
                            res.HolidayMovementPredictionNote, holidayGivenMatches.Count, holAvgGross, holAvgNet, string.Join(" | ", holTags.ToArray()));
                    }
                    else
                    {
                        res.PastHolidayGivenFaresSummary = string.Format(
                            CultureInfo.InvariantCulture,
                            "{0} — Geçmiş bayram pencerelerinde ({1}) bu parkurda kayıtlı grup ücreti bulunamadı.",
                            res.HolidayMovementPredictionNote, res.ShiftedPastHolidayWindowText);
                    }
                }

                // 3C. Aynı Miladi Takvim Günü ve Aynı Ay Eşleşmeleri (Normal gün taleplerinde geçen seneki kaymış bayram verilerini kesin olarak ayır!)
                List<PastGivenGroupFareRow> poolForCalendarMatch = routeGiven;
                if (!res.IsReligiousHolidayRequest)
                {
                    ReligiousHolidayPeriod dummyHolCal;
                    poolForCalendarMatch = routeGiven
                        .Where(x => !x.ParsedFlightDate.HasValue || !RouteMileageAndTaxManager.IsDateInReligiousHolidayWave(x.ParsedFlightDate.Value, out dummyHolCal))
                        .ToList();
                }

                List<PastGivenGroupFareRow> sameDateGiven = new List<PastGivenGroupFareRow>();
                if (reqMonth > 0 && reqDay > 0)
                {
                    sameDateGiven = poolForCalendarMatch
                        .Where(x => x.Month == reqMonth && x.Day > 0 && Math.Abs(x.Day - reqDay) <= 3)
                        .OrderBy(x => Math.Abs(x.Day - reqDay))
                        .ThenByDescending(x => x.PaxCount)
                        .ToList();
                }

                List<PastGivenGroupFareRow> sameMonthGiven = reqMonth > 0
                    ? poolForCalendarMatch.Where(x => x.Month == reqMonth).ToList()
                    : poolForCalendarMatch;

                List<PastGivenGroupFareRow> matchedCandidates;
                if (res.IsReligiousHolidayRequest && res.MatchedPastHolidayGivenFares.Count > 0)
                {
                    // Bayram talebinde önceliği geçmiş yılların gerçek Ramazan/Kurban Bayramı kayıtlarına ver!
                    matchedCandidates = res.MatchedPastHolidayGivenFares
                        .Concat(sameDateGiven)
                        .Concat(sameMonthGiven)
                        .Distinct()
                        .ToList();
                }
                else
                {
                    matchedCandidates = sameDateGiven
                        .Concat(res.MatchedPastDowGivenFares)
                        .Concat(sameMonthGiven)
                        .Distinct()
                        .ToList();
                    if (matchedCandidates.Count == 0)
                        matchedCandidates = poolForCalendarMatch;
                }

                res.MatchedPastGivenFares = matchedCandidates.Take(20).ToList();

                // Geçmiş Tarihli (Önceki Yıllar) vs Gelecek / İleri Tarihli (Talep Yılı ve Sonrası) ayrımı
                res.MatchedPastHistoryFares = matchedCandidates
                    .Where(x => (x.Year > 0 && x.Year < pivotYear) || (x.Year == 0 && x.ParsedFlightDate.HasValue && x.ParsedFlightDate.Value.Year < pivotYear))
                    .Take(15)
                    .ToList();

                res.MatchedFutureGivenFares = routeGiven
                    .Where(x => ((x.Year >= pivotYear) || (x.ParsedFlightDate.HasValue && x.ParsedFlightDate.Value.Year >= pivotYear)) &&
                                (reqMonth <= 0 || x.Month == reqMonth || (res.IsReligiousHolidayRequest && matchedHolidayPeriod != null && x.ParsedFlightDate.HasValue && x.ParsedFlightDate.Value >= matchedHolidayPeriod.WaveStart && x.ParsedFlightDate.Value <= matchedHolidayPeriod.WaveEnd)))
                    .Take(15)
                    .ToList();

                // Eğer hepsi aynı yıldaysa ve geçmiş liste boş kaldıysa, bugünden önceki uçuşları geçmişe, bugünden sonrakileri ileri tarihe ayır
                if (res.MatchedPastHistoryFares.Count == 0 && res.MatchedFutureGivenFares.Count > 0 &&
                    res.MatchedFutureGivenFares.Any(x => x.ParsedFlightDate.HasValue && x.ParsedFlightDate.Value.Date < DateTime.Today))
                {
                    res.MatchedPastHistoryFares = matchedCandidates
                        .Where(x => x.ParsedFlightDate.HasValue && x.ParsedFlightDate.Value.Date < DateTime.Today)
                        .Take(15)
                        .ToList();
                    res.MatchedFutureGivenFares = matchedCandidates
                        .Where(x => !x.ParsedFlightDate.HasValue || x.ParsedFlightDate.Value.Date >= DateTime.Today)
                        .Take(15)
                        .ToList();
                }

                List<PastGivenGroupFareRow> displayPastList = res.MatchedPastHistoryFares.Count > 0
                    ? res.MatchedPastHistoryFares
                    : res.MatchedPastGivenFares;

                if (displayPastList.Count > 0)
                {
                    List<string> pastTags = new List<string>();
                    foreach (PastGivenGroupFareRow g in displayPastList.Take(4))
                    {
                        pastTags.Add(FormatPoolRowCompactTagWithDow(g));
                    }
                    string prefix = res.IsReligiousHolidayRequest && res.MatchedPastHolidayGivenFares.Count > 0
                        ? "🌙 Geçmiş Bayram: "
                        : (sameDateGiven.Count > 0 ? "" : "Aynı Ay/DOW: ");
                    res.PastDateGivenFaresSummary = prefix + string.Join(" | ", pastTags.ToArray());
                }

                if (res.MatchedFutureGivenFares.Count > 0)
                {
                    List<string> futTags = new List<string>();
                    foreach (PastGivenGroupFareRow g in res.MatchedFutureGivenFares.Take(4))
                    {
                        futTags.Add(FormatPoolRowCompactTagWithDow(g));
                    }
                    res.FutureGivenFaresSummary = string.Join(" | ", futTags.ToArray());
                }

                List<PastGivenGroupFareRow> statPool = (res.IsReligiousHolidayRequest && res.MatchedPastHolidayGivenFares.Count > 0)
                    ? res.MatchedPastHolidayGivenFares
                    : (sameMonthGiven.Count > 0 ? sameMonthGiven : poolForCalendarMatch);

                if (statPool.Count > 0)
                {
                    double avgGross = Math.Round(statPool.Average(x => x.GrossTotalUnitFare), 0, MidpointRounding.AwayFromZero);
                    double avgNet = Math.Round(statPool.Average(x => x.NetBaseYrUnitFare), 0, MidpointRounding.AwayFromZero);
                    double minGross = Math.Round(statPool.Min(x => x.GrossTotalUnitFare), 0, MidpointRounding.AwayFromZero);
                    double maxGross = Math.Round(statPool.Max(x => x.GrossTotalUnitFare), 0, MidpointRounding.AwayFromZero);
                    res.PastGivenAvgFare = avgGross;
                    res.PastGivenAvgNetBaseYr = avgNet;
                    res.PastMonthGivenFaresSummary = string.Format(CultureInfo.InvariantCulture,
                        "Ort.Toplam: {0:0} {1} (Vergisiz Base+YR: {2:0} {1} | Min:{3:0}-Max:{4:0} | {5} Talep)",
                        avgGross, statPool[0].Currency, avgNet, minGross, maxGross, statPool.Count);

                    // Seri ("6") / Hac-Umre ("G") / Münferit Kırılım Özeti
                    res.CategoryBreakdownSummary = BuildPoolCategoryBreakdownSummary(statPool);
                }
            }
            else if (res.IsReligiousHolidayRequest)
            {
                res.PastHolidayGivenFaresSummary = res.HolidayMovementPredictionNote;
            }

            // 4. YIELD MANAGEMENT KARAR MOTORU (GEÇMİŞ CAP/CYCLE & İLERİ KAPASİTE/KONMA GERÇEK KAPASİTE + ATIL KAPASİTE + İKAME MALİYETİ)
            int activePastCap = res.PastRealCapacity > 0
                ? res.PastRealCapacity
                : (res.ForwardRealCapacity > 0 ? res.ForwardRealCapacity : cap);
            int activeForwardCap = res.ForwardRealCapacity > 0
                ? res.ForwardRealCapacity
                : activePastCap;

            if (res.PastRealCapacity > 0)
            {
                res.PastCapacitySharePct = Math.Round((reqPax * 100.0) / res.PastRealCapacity, 0, MidpointRounding.AwayFromZero);
            }
            if (res.ForwardRealCapacity > 0)
            {
                res.ForwardCapacitySharePct = Math.Round((reqPax * 100.0) / res.ForwardRealCapacity, 0, MidpointRounding.AwayFromZero);
            }

            cap = activePastCap;
            res.AircraftCapacity = cap;
            res.CabinBlockSharePct = res.PastRealCapacity > 0
                ? res.PastCapacitySharePct
                : (res.ForwardRealCapacity > 0
                    ? res.ForwardCapacitySharePct
                    : Math.Round((reqPax * 100.0) / cap, 0, MidpointRounding.AwayFromZero));

            List<string> capFormulaParts = new List<string>();
            if (res.PastRealCapacity > 0)
            {
                capFormulaParts.Add(string.Format(
                    CultureInfo.InvariantCulture,
                    "Geçmiş CAP/CYCLE: {0} Koltuk ({1:0}/{2:0} • Grup Yüzdesi: %{3:0})",
                    res.PastRealCapacity,
                    res.PastRawCap > 0 ? res.PastRawCap : res.PastRealCapacity,
                    res.PastRawCycle > 0 ? res.PastRawCycle : 1.0,
                    res.PastCapacitySharePct));
            }
            if (res.ForwardRealCapacity > 0)
            {
                capFormulaParts.Add(string.Format(
                    CultureInfo.InvariantCulture,
                    "İleri Kapasite/Konma: {0} Koltuk ({1:0}/{2:0} • Grup Yüzdesi: %{3:0})",
                    res.ForwardRealCapacity,
                    res.ForwardRawCap > 0 ? res.ForwardRawCap : res.ForwardRealCapacity,
                    res.ForwardRawCycle > 0 ? res.ForwardRawCycle : 1.0,
                    res.ForwardCapacitySharePct));
            }
            if (capFormulaParts.Count == 0)
            {
                capFormulaParts.Add(string.Format(
                    CultureInfo.InvariantCulture,
                    "Varsayılan Kapasite: {0} Koltuk (Grup Yüzdesi: %{1:0})",
                    cap, res.CabinBlockSharePct));
            }
            res.CapacityFormulaSummary = string.Join(" | ", capFormulaParts.ToArray());

            double refLf = 75.0;
            double refUnitRev = 100.0;

            if (res.IsReligiousHolidayRequest && res.HasPastHolidayFlightMatch)
            {
                // Ramazan / Kurban Bayramı talebinde geçen senenin aynı miladi günü bayram olmadığı için yanıltıcıdır;
                // doğrudan geçmiş yılların gerçek Ramazan/Kurban Bayramı gerçekleşen LF ve UNIT_REV değerlerini baz al!
                refLf = Math.Max(res.PastHolidayAvgLfPct, res.HasPastDailyMatch ? res.PastDailyLfPct : 0.0);
                refUnitRev = Math.Max(res.PastHolidayAvgUnitRev, res.HasPastDailyMatch ? res.PastDailyUnitRev : 0.0);
            }
            else if (res.HasPastDailyMatch && res.HasPastMonthlyMatch)
            {
                refLf = res.PastDailyLfPct;
                if (res.PastDailyUnitRev < res.PastMonthlyAvgUnitRev * 0.92)
                {
                    refUnitRev = Math.Round(res.PastDailyUnitRev * 0.65 + res.PastMonthlyAvgUnitRev * 0.35, 0, MidpointRounding.AwayFromZero);
                }
                else
                {
                    refUnitRev = res.PastDailyUnitRev;
                }
            }
            else if (res.HasPastDailyMatch)
            {
                refLf = res.PastDailyLfPct;
                refUnitRev = res.PastDailyUnitRev;
            }
            else if (res.HasPastDowFlightMatch)
            {
                refLf = res.PastDowFlightLfPct;
                refUnitRev = res.PastDowFlightUnitRev;
            }
            else if (res.HasPastMonthlyMatch)
            {
                refLf = res.PastMonthlyAvgLfPct;
                refUnitRev = res.PastMonthlyAvgUnitRev;
            }
            else if (res.HasForwardDailyMatch)
            {
                refLf = Math.Max(65.0, res.ForwardDailyLfPct);
                refUnitRev = res.ForwardDailyUnitRev > 0 ? res.ForwardDailyUnitRev : 120.0;
            }
            else if (res.HasForwardMonthlyMatch)
            {
                refLf = Math.Max(65.0, res.ForwardMonthlyAvgLfPct);
                refUnitRev = res.ForwardMonthlyAvgUnitRev > 0 ? res.ForwardMonthlyAvgUnitRev : 120.0;
            }
            else if (res.PastGivenAvgNetBaseYr.HasValue && res.PastGivenAvgNetBaseYr.Value > 0)
            {
                refLf = 80.0;
                refUnitRev = res.PastGivenAvgNetBaseYr.Value;
            }
            else if (res.PastGivenAvgFare.HasValue && res.PastGivenAvgFare.Value > 0)
            {
                refLf = 80.0;
                refUnitRev = res.PastGivenAvgFare.Value;
            }

            // Haftanın aynı günü (DOW) geçen sene daha yüksek talep/gelir ürettiyse (örn. Sömestr Cuma/Cumartesi başlangıcı kayması) referansı güçlendir
            if (res.HasPastDowFlightMatch && res.PastDowFlightUnitRev > refUnitRev)
            {
                refUnitRev = Math.Round(refUnitRev * 0.60 + res.PastDowFlightUnitRev * 0.40, 0, MidpointRounding.AwayFromZero);
                if (res.PastDowFlightLfPct > refLf)
                    refLf = Math.Round(refLf * 0.60 + res.PastDowFlightLfPct * 0.40, 0, MidpointRounding.AwayFromZero);
            }

            // Eğer Ramazan/Kurban Bayramı talebiyse ve geçmiş bayramlarda verilen acente Base+YR ortalaması daha yüksekse referans tabanı koru
            if (res.IsReligiousHolidayRequest && res.PastHolidayGivenAvgNetBaseYr.HasValue && res.PastHolidayGivenAvgNetBaseYr.Value > refUnitRev)
            {
                refUnitRev = Math.Round(refUnitRev * 0.40 + res.PastHolidayGivenAvgNetBaseYr.Value * 0.60, 0, MidpointRounding.AwayFromZero);
                refLf = Math.Max(refLf, 86.0);
            }

            if (res.HasForwardDailyMatch && res.ForwardDailyUnitRev > refUnitRev && res.ForwardDailyLfPct >= 30.0)
            {
                refUnitRev = Math.Round(refUnitRev * 0.70 + res.ForwardDailyUnitRev * 0.30, 0, MidpointRounding.AwayFromZero);
            }
            else if (res.HasForwardMonthlyMatch && res.ForwardMonthlyAvgUnitRev > refUnitRev * 1.08 && res.ForwardMonthlyAvgLfPct >= 35.0)
            {
                refUnitRev = Math.Round(refUnitRev * 0.80 + res.ForwardMonthlyAvgUnitRev * 0.20, 0, MidpointRounding.AwayFromZero);
            }

            res.ReferenceLfPct = Math.Round(refLf, 0, MidpointRounding.AwayFromZero);
            res.ReferenceBaseUnitRev = Math.Round(refUnitRev, 0, MidpointRounding.AwayFromZero);

            int expectedSoldSeats = (int)Math.Round(cap * (refLf / 100.0), MidpointRounding.AwayFromZero);
            int expectedIdleSeats = Math.Max(0, cap - expectedSoldSeats);

            int effectiveIdleSeats = expectedIdleSeats;
            if (res.HasForwardDailyMatch && res.ForwardDailyRemainingSeats < effectiveIdleSeats)
            {
                effectiveIdleSeats = res.ForwardDailyRemainingSeats;
            }

            res.ReferenceIdleSeats = effectiveIdleSeats;
            res.IdleSeatsUsedByGroup = Math.Min(reqPax, effectiveIdleSeats);
            res.DisplacedRetailSeats = Math.Max(0, reqPax - effectiveIdleSeats);
            res.DisplacementRatioPct = reqPax > 0 ? Math.Round((res.DisplacedRetailSeats * 100.0) / reqPax, 0, MidpointRounding.AwayFromZero) : 0.0;

            double fwGroupSharePct = res.ForwardCapacitySharePct > 0
                ? res.ForwardCapacitySharePct
                : Math.Round((reqPax * 100.0) / activeForwardCap, 0, MidpointRounding.AwayFromZero);

            if (res.HasForwardDailyMatch)
            {
                res.PostGroupProjectedLfPct = Math.Round(res.ForwardDailyLfPct + fwGroupSharePct, 0, MidpointRounding.AwayFromZero);
            }
            else
            {
                res.PostGroupProjectedLfPct = Math.Round(refLf + (res.DisplacedRetailSeats * 100.0 / cap), 0, MidpointRounding.AwayFromZero);
            }

            double marginalMultiplier = 1.12 + Math.Max(0.0, (refLf - 60.0) / 100.0) * 0.206;
            res.MarginalDisplacedSeatFare = Math.Round(refUnitRev * marginalMultiplier, 0, MidpointRounding.AwayFromZero);

            double optimumFare;
            if (res.DisplacedRetailSeats > 0)
            {
                double idlePortionCost = res.IdleSeatsUsedByGroup * refUnitRev;
                double displacedPortionCost = res.DisplacedRetailSeats * (refUnitRev * marginalMultiplier);
                optimumFare = (idlePortionCost + displacedPortionCost) / reqPax;

                if (effectiveIdleSeats == 0)
                {
                    optimumFare *= 1.05;
                }
            }
            else
            {
                double absorptionRatio = effectiveIdleSeats > 0 ? (double)reqPax / effectiveIdleSeats : 1.0;
                if (refLf >= 80.0 || absorptionRatio >= 0.75)
                {
                    optimumFare = refUnitRev * (1.0 + Math.Max(0.0, (absorptionRatio - 0.60) * 0.08));
                }
                else if (refLf < 68.0 && !res.IsPeakDate && (!res.HasForwardDailyMatch || res.ForwardDailyLfPct < 35.0))
                {
                    optimumFare = refUnitRev * 0.96;
                }
                else
                {
                    optimumFare = refUnitRev;
                }
            }

            if (res.HasForwardDailyMatch)
            {
                if (res.ForwardDailyLfPct + fwGroupSharePct > 100.0)
                {
                    optimumFare = Math.Max(optimumFare, refUnitRev * 1.18);
                }
                else if (res.ForwardDailyLfPct >= 70.0)
                {
                    optimumFare *= 1.05;
                }
                else if (res.ForwardDailyLfPct >= 50.0)
                {
                    optimumFare *= 1.02;
                }
            }

            if (res.HasPastMonthlyMatch && res.PastMonthlyAvgUnitRev > optimumFare && res.PastMonthlyAvgLfPct >= 82.0)
            {
                optimumFare = Math.Round(optimumFare * 0.75 + res.PastMonthlyAvgUnitRev * 0.25, 2);
            }

            // Madde 1: Hat özelinde Peak (Tatil / Bayram / Özel Dönem) tarihlerde Peak koruma primi uygula
            if (res.IsPeakDate)
            {
                double rulePct = (matchedPeakRule != null && matchedPeakRule.PremiumPct > 0) ? Math.Max(6.0, matchedPeakRule.PremiumPct) : 10.0;
                double minPeakProtected = Math.Max(refUnitRev * (1.0 + rulePct / 100.0), refUnitRev + 8.0);
                if (optimumFare < minPeakProtected)
                    optimumFare = minPeakProtected;
            }

            double roundedOptimum = Math.Round(optimumFare, 0, MidpointRounding.AwayFromZero);
            res.PrimaryRecommendedFare = roundedOptimum;

            // 5. EN AZ 1, EN FAZLA 3 SEVİYE ÜCRET KADEMELENDİRMESİ
            bool isCriticalOverflow = (res.HasForwardDailyMatch && (res.ForwardDailyLfPct + fwGroupSharePct > 100.0)) ||
                                      (refLf >= 96.0 && res.DisplacementRatioPct >= 60.0);

            if (isCriticalOverflow)
            {
                res.RecommendedTierCount = 1;
                res.Tier1Fare = Math.Max(roundedOptimum, Math.Round(res.MarginalDisplacedSeatFare, 0, MidpointRounding.AwayFromZero));
                res.PrimaryRecommendedFare = res.Tier1Fare;
                res.Tier1Label = "Tek Seviye (Tam Gelir & Kapasite Koruması)";
                res.Tier2Fare = null;
                res.Tier3Fare = null;
                res.FormattedTiersSummary = string.Format(CultureInfo.InvariantCulture,
                    "Tek Seviye (Base+YR): {0:0} {1} (Vergi Dahil: {2:0.##} {1})",
                    res.Tier1Fare, res.Currency, res.Tier1Fare + res.RouteTaxUsd);
                res.StrategyBadge = "🚨 KRİTİK KAPASİTE (TEK SEVİYE KORUMA)";
            }
            else if (res.DisplacedRetailSeats > 0)
            {
                res.RecommendedTierCount = 3;
                double tier1 = Math.Max(Math.Round(refUnitRev + 2.0, 0, MidpointRounding.AwayFromZero), Math.Round(roundedOptimum * 0.95, 0, MidpointRounding.AwayFromZero));
                if (tier1 >= roundedOptimum) tier1 = Math.Max(1.0, roundedOptimum - 5.0);
                double tier2 = roundedOptimum;
                double tier3 = Math.Max(tier2 + 8.0, Math.Round(Math.Max(roundedOptimum * 1.08, res.MarginalDisplacedSeatFare), 0, MidpointRounding.AwayFromZero));

                res.Tier1Fare = tier1;
                res.Tier1Label = "1. Seviye (Taban / Hızlı Biletleme)";
                res.Tier2Fare = tier2;
                res.Tier2Label = "2. Seviye (Önerilen EMSR Kararı)";
                res.Tier3Fare = tier3;
                res.Tier3Label = "3. Seviye (Tavan / Tam İkame & Esnek Opsiyon)";
                res.PrimaryRecommendedFare = tier2;

                res.FormattedTiersSummary = string.Format(CultureInfo.InvariantCulture,
                    "1.Seviye: {0:0} {3}  |  2.Seviye (Önerilen): {1:0} {3}  |  3.Seviye: {2:0} {3}",
                    tier1, tier2, tier3, res.Currency);

                res.TrancheSplitSuggestion = string.Format(CultureInfo.InvariantCulture,
                    "İlk {0} PAX (Atıl Kapasite): {1:0} {4} + Kalan {2} PAX (İkame): {3:0} {4} ➔ Ort: {5:0} {4}",
                    res.IdleSeatsUsedByGroup, refUnitRev, res.DisplacedRetailSeats, res.MarginalDisplacedSeatFare, res.Currency, tier2);

                res.StrategyBadge = string.Format(CultureInfo.InvariantCulture,
                    "🔥 ATIL KAPASİTE AŞIMI (+{0} PAX İKAME)", res.DisplacedRetailSeats);
            }
            else if (refLf >= 78.0 || res.IsPeakDate)
            {
                res.RecommendedTierCount = 2;
                double tier1 = roundedOptimum;
                double tier2 = Math.Max(tier1 + 7.0, Math.Round(roundedOptimum * 1.07, 0, MidpointRounding.AwayFromZero));

                res.Tier1Fare = tier1;
                res.Tier1Label = "1. Seviye (Önerilen Optimum Ücret)";
                res.Tier2Fare = tier2;
                res.Tier2Label = "2. Seviye (Esnek Opsiyon / Üst Koruma)";
                res.Tier3Fare = null;
                res.PrimaryRecommendedFare = tier1;

                res.FormattedTiersSummary = string.Format(CultureInfo.InvariantCulture,
                    "1.Seviye (Önerilen): {0:0} {2}  |  2.Seviye (Üst): {1:0} {2}",
                    tier1, tier2, res.Currency);

                res.TrancheSplitSuggestion = string.Format(CultureInfo.InvariantCulture,
                    "Atıl Kapasite ({0} Koltuk) İçinde Kalıyor ➔ Tek Blok: {1:0} {2}",
                    res.ReferenceIdleSeats, tier1, res.Currency);

                res.StrategyBadge = "⚖ DENGELİ EMSR KORUMA (2 SEVİYE)";
            }
            else
            {
                res.RecommendedTierCount = 3;
                double tier1 = Math.Round(refUnitRev * 0.91, 0, MidpointRounding.AwayFromZero);
                double tier2 = roundedOptimum;
                double tier3 = Math.Round(Math.Max(refUnitRev * 1.04, roundedOptimum * 1.06), 0, MidpointRounding.AwayFromZero);
                if (tier1 >= tier2) tier1 = Math.Max(1.0, tier2 - 6.0);
                if (tier3 <= tier2) tier3 = tier2 + 6.0;

                res.Tier1Fare = tier1;
                res.Tier1Label = "1. Seviye (Doluluk Teşvik / Erken Ödeme)";
                res.Tier2Fare = tier2;
                res.Tier2Label = "2. Seviye (Önerilen Baz Grup Ücreti)";
                res.Tier3Fare = tier3;
                res.Tier3Label = "3. Seviye (Standart / Uzun Opsiyon)";
                res.PrimaryRecommendedFare = tier2;

                res.FormattedTiersSummary = string.Format(CultureInfo.InvariantCulture,
                    "1.Seviye (Teşvik): {0:0} {3}  |  2.Seviye (Önerilen): {1:0} {3}  |  3.Seviye: {2:0} {3}",
                    tier1, tier2, tier3, res.Currency);

                res.TrancheSplitSuggestion = string.Format(CultureInfo.InvariantCulture,
                    "Yüksek Boş Kapasite ({0} Koltuk) ➔ Doluluk Artırıcı Kademeli Teklif",
                    res.ReferenceIdleSeats);

                res.StrategyBadge = "🟢 KAPASİTE DOLDURMA / TEŞVİK (3 SEVİYE)";
            }

            if (res.IsReligiousHolidayRequest && !string.IsNullOrWhiteSpace(res.HolidayMovementPredictionNote))
            {
                string shortPred = string.Equals(res.ReligiousHolidayCode, "RAMAZAN", StringComparison.OrdinalIgnoreCase)
                    ? "🌙 (Acente Ramazan Bayramını talep ediyor)"
                    : "🕋 (Acente Kurban Bayramını talep ediyor)";
                res.StrategyBadge = shortPred + " | " + res.StrategyBadge;
            }
            else if (res.IsPeakDate)
            {
                res.StrategyBadge = "🔥 PEAK (" + res.PeakReason + ") | " + res.StrategyBadge;
            }

            // 5A-2. ÖNERİLEN ÜCRETLERDE DÜŞÜK ÜCRETLERİN ORTALAMASINDAN "LOW", YÜKSEK ÜCRETLERİN ORTALAMASINDAN "HIGH" HESAPLA
            List<double> candidateFares = new List<double>();
            double minReasonable = Math.Max(5.0, refUnitRev * 0.45);
            double maxReasonable = Math.Max(500.0, refUnitRev * 2.25);
            Action<double> addCandidateIfValid = (val) =>
            {
                double rVal = Math.Round(val, 0, MidpointRounding.AwayFromZero);
                if (rVal >= minReasonable && rVal <= maxReasonable)
                    candidateFares.Add(rVal);
            };

            if (roundedOptimum > 0) candidateFares.Add(roundedOptimum);
            if (res.HasPastDailyMatch && res.PastDailyUnitRev > 0) addCandidateIfValid(res.PastDailyUnitRev);
            if (res.HasPastMonthlyMatch && res.PastMonthlyAvgUnitRev > 0) addCandidateIfValid(res.PastMonthlyAvgUnitRev);
            if (res.HasPastDowFlightMatch && res.PastDowFlightUnitRev > 0) addCandidateIfValid(res.PastDowFlightUnitRev);
            if (res.HasForwardDailyMatch && res.ForwardDailyUnitRev > 0) addCandidateIfValid(res.ForwardDailyUnitRev);
            if (res.HasForwardMonthlyMatch && res.ForwardMonthlyAvgUnitRev > 0) addCandidateIfValid(res.ForwardMonthlyAvgUnitRev);

            if (res.MatchedPastGivenFares != null && res.MatchedPastGivenFares.Count > 0)
            {
                for (int pf = 0; pf < res.MatchedPastGivenFares.Count; pf++)
                {
                    PastGivenGroupFareRow pRow = res.MatchedPastGivenFares[pf];
                    if (pRow == null) continue;
                    double pNet = pRow.NetBaseYrUnitFare > 0 ? pRow.NetBaseYrUnitFare : pRow.GivenUnitFare;
                    if (pNet > 0) addCandidateIfValid(pNet);
                }
            }
            else if (res.PastGivenAvgNetBaseYr.HasValue && res.PastGivenAvgNetBaseYr.Value > 0)
            {
                addCandidateIfValid(res.PastGivenAvgNetBaseYr.Value);
            }

            if (res.PastDowGivenFaresCount > 0 && res.PastDowGivenAvgNetBaseYr.HasValue && res.PastDowGivenAvgNetBaseYr.Value > 0)
                addCandidateIfValid(res.PastDowGivenAvgNetBaseYr.Value);
            if (res.ForwardMonthlyGivenCount > 0 && res.ForwardMonthlyGivenAvgBaseYr > 0)
                addCandidateIfValid(res.ForwardMonthlyGivenAvgBaseYr);

            if (candidateFares.Count < 2)
            {
                if (refUnitRev > 0 && Math.Abs(Math.Round(refUnitRev, 0, MidpointRounding.AwayFromZero) - roundedOptimum) >= 1.0)
                    candidateFares.Add(Math.Round(refUnitRev, 0, MidpointRounding.AwayFromZero));
                if (res.Tier2Fare.HasValue && res.Tier2Fare.Value > 0)
                    candidateFares.Add(Math.Round(res.Tier2Fare.Value, 0, MidpointRounding.AwayFromZero));
                if (res.Tier3Fare.HasValue && res.Tier3Fare.Value > 0)
                    candidateFares.Add(Math.Round(res.Tier3Fare.Value, 0, MidpointRounding.AwayFromZero));
            }

            if (candidateFares.Count == 0)
            {
                candidateFares.Add(Math.Max(10.0, roundedOptimum));
            }
            candidateFares.Sort();

            double meanCand = candidateFares.Average();
            List<double> lowCandidates = candidateFares.Where(x => x < meanCand).ToList();
            if (lowCandidates.Count == 0) lowCandidates = candidateFares.Where(x => x <= meanCand).ToList();
            List<double> highCandidates = candidateFares.Where(x => x > meanCand).ToList();
            if (highCandidates.Count == 0) highCandidates = candidateFares.Where(x => x >= meanCand).ToList();
            if (lowCandidates.Count == 0) lowCandidates.Add(candidateFares[0]);
            if (highCandidates.Count == 0) highCandidates.Add(candidateFares[candidateFares.Count - 1]);

            double lowBaseYr = Math.Round(lowCandidates.Average(), 0, MidpointRounding.AwayFromZero);
            double highBaseYr = Math.Round(highCandidates.Average(), 0, MidpointRounding.AwayFromZero);
            if (highBaseYr <= lowBaseYr)
            {
                highBaseYr = Math.Max(lowBaseYr + 6.0, Math.Round(lowBaseYr * 1.07, 0, MidpointRounding.AwayFromZero));
            }

            double roundedTax = Math.Round(res.RouteTaxUsd, 0, MidpointRounding.AwayFromZero);
            res.RouteTaxUsd = roundedTax;
            res.RecommendedLowBaseYr = lowBaseYr;
            res.RecommendedHighBaseYr = highBaseYr;
            res.RecommendedLowTotalWithTax = Math.Round(lowBaseYr + roundedTax, 0, MidpointRounding.AwayFromZero);
            res.RecommendedHighTotalWithTax = Math.Round(highBaseYr + roundedTax, 0, MidpointRounding.AwayFromZero);

            res.RecommendedTierCount = 2;
            res.Tier1Fare = lowBaseYr;
            res.Tier1TotalWithTax = res.RecommendedLowTotalWithTax;
            res.Tier1Label = "LOW (Düşük Önerilen Ücret Ortalaması)";
            res.Tier2Fare = highBaseYr;
            res.Tier2TotalWithTax = res.RecommendedHighTotalWithTax;
            res.Tier2Label = "HIGH (Yüksek Önerilen Ücret Ortalaması)";
            res.Tier3Fare = null;
            res.Tier3TotalWithTax = null;

            // Net (Base+YR) ve Vergi Dahil (Toplam) değerlerini doldur
            res.PrimaryRecommendedFare = lowBaseYr;
            res.PrimaryRecommendedBaseYr = lowBaseYr;
            res.PrimaryRecommendedTotalWithTax = res.RecommendedLowTotalWithTax;
            res.FormattedTiersSummary = string.Format(CultureInfo.InvariantCulture,
                "LOW: {0:0} {2} (Toplam: {3:0} {2})  |  HIGH: {1:0} {2} (Toplam: {4:0} {2})",
                lowBaseYr, highBaseYr, res.Currency, res.RecommendedLowTotalWithTax, res.RecommendedHighTotalWithTax);
            res.LowHighCalculationNote = string.Format(CultureInfo.InvariantCulture,
                "Düşük Ücretler Ort. (LOW): {0:0} {2} [+{3:0}$ Vergi = {4:0} {2}]  |  Yüksek Ücretler Ort. (HIGH): {1:0} {2} [+{3:0}$ Vergi = {5:0} {2}]",
                lowBaseYr, highBaseYr, res.Currency, roundedTax, res.RecommendedLowTotalWithTax, res.RecommendedHighTotalWithTax);

            // 5A-3. MANUEL SERIES REFERANS ÇAPASI (Geçen yıl aynı dönem/acenteye verilen kademeleri koruyup yıllık artış + talep/Peak farkıyla güncelle)
            ApplyManualSeriesReferenceAnchor(res, req, routeGiven, reqMonth, reqYear, matchedPeakRule, manualRefOptions);

            // 5B. Bacak Bazlı Aylık Analiz Tablo Verilerini ve Anlatımını (Geçmiş Dönem Aylık & İleri Tarihli Aylık) Hazırla
            PopulateLegMonthlyBreakdownAndNarrative(res, routePast, routeForward, routeGiven, reqMonth, reqYear, cap);

            res.JourneyLegCount = 1;
            res.JourneyLowBaseYr = res.RecommendedLowBaseYr > 0 ? res.RecommendedLowBaseYr : res.PrimaryRecommendedBaseYr;
            res.JourneyHighBaseYr = res.RecommendedHighBaseYr > 0 ? res.RecommendedHighBaseYr : (res.Tier2Fare ?? res.PrimaryRecommendedBaseYr);
            res.JourneyPrimaryBaseYr = res.PrimaryRecommendedBaseYr > 0 ? res.PrimaryRecommendedBaseYr : res.RecommendedLowBaseYr;

            // 6. DETAYLI YIELD MANAGEMENT ANALİZ YORUMU OLUŞTUR
            res.YieldCommentary = BuildDetailedYieldCommentary(res);
            return res;
        }

        private static string NormalizeAgencyMatchKey(string agencyName)
        {
            if (string.IsNullOrWhiteSpace(agencyName))
                return "";
            string s = agencyName.Trim().ToUpperInvariant()
                .Replace("İ", "I").Replace("ı", "I")
                .Replace("Ş", "S").Replace("ş", "S")
                .Replace("Ğ", "G").Replace("ğ", "G")
                .Replace("Ü", "U").Replace("ü", "U")
                .Replace("Ö", "O").Replace("ö", "O")
                .Replace("Ç", "C").Replace("ç", "C");
            s = Regex.Replace(s, @"[^A-Z0-9\s]", " ");
            string[] stopWords = new string[] { "TURIZM", "TOURISM", "TRAVEL", "SEYAHAT", "TOURS", "TOUR", "TUR", "ACENTE", "AGENCY", "TALEBI", "LTD", "STI", "TIC", "SAN", "AS", "LLC", "INC", "GMBH", "CO" };
            string[] tokens = s.Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            List<string> kept = new List<string>();
            for (int i = 0; i < tokens.Length; i++)
            {
                string tk = tokens[i];
                bool isStop = false;
                for (int j = 0; j < stopWords.Length; j++)
                {
                    if (tk == stopWords[j]) { isStop = true; break; }
                }
                if (!isStop && tk.Length > 0)
                    kept.Add(tk);
            }
            return string.Join(" ", kept.ToArray()).Trim();
        }

        private static bool AgencyNamesMatch(string a, string b)
        {
            string ka = NormalizeAgencyMatchKey(a);
            string kb = NormalizeAgencyMatchKey(b);
            if (string.IsNullOrEmpty(ka) || string.IsNullOrEmpty(kb))
                return false;
            if (string.Equals(ka, kb, StringComparison.OrdinalIgnoreCase))
                return true;
            if (ka.Length >= 4 && kb.Length >= 4 && (ka.Contains(kb) || kb.Contains(ka)))
                return true;
            return false;
        }

        private static void GetSeasonalPeriodWindow(int month, out int startMonth, out int endMonth, out string label)
        {
            if (month >= 1 && month <= 4)
            {
                startMonth = 1;
                endMonth = 4;
                label = "Oca-Nis";
            }
            else if (month >= 5 && month <= 8)
            {
                startMonth = 5;
                endMonth = 8;
                label = "May-Ağu";
            }
            else if (month >= 9 && month <= 12)
            {
                startMonth = 9;
                endMonth = 12;
                label = "Eyl-Ara";
            }
            else
            {
                startMonth = 1;
                endMonth = 12;
                label = "Tüm Yıl";
            }
        }

        private static void ApplyManualSeriesReferenceAnchor(
            FareWizardAnalysisResult res,
            AgencyFareRequestInput req,
            List<PastGivenGroupFareRow> routeGiven,
            int reqMonth,
            int reqYear,
            RoutePeakDateRule matchedPeakRule,
            ManualReferencePricingOptions manualRefOptions)
        {
            if (res == null || routeGiven == null || routeGiven.Count == 0)
                return;

            List<PastGivenGroupFareRow> allManualOnRoute = routeGiven
                .Where(x => x != null && x.IsManualReference && x.NetBaseYrUnitFare > 0.0)
                .ToList();

            if (allManualOnRoute.Count == 0)
                return;

            ManualReferencePricingOptions opts = manualRefOptions ?? new ManualReferencePricingOptions();
            int pivotYear = reqYear > 0 ? reqYear : DateTime.Today.Year;

            // Mümkünse önceki yıllara (veya bugünden önceki) ait manuel kayıtları öncelikle baz al
            List<PastGivenGroupFareRow> priorYearManual = allManualOnRoute
                .Where(x => (x.Year > 0 && x.Year < pivotYear) || (x.ParsedFlightDate.HasValue && x.ParsedFlightDate.Value.Year < pivotYear))
                .ToList();
            List<PastGivenGroupFareRow> workingManual = priorYearManual.Count > 0 ? priorYearManual : allManualOnRoute;

            int seasonStart, seasonEnd;
            string seasonLabel;
            GetSeasonalPeriodWindow(reqMonth, out seasonStart, out seasonEnd, out seasonLabel);

            List<PastGivenGroupFareRow> sameAgencyAll = workingManual
                .Where(x => AgencyNamesMatch(req != null ? req.AgencyName : "", x.AgencyName))
                .ToList();
            List<PastGivenGroupFareRow> sameAgencySeason = reqMonth > 0
                ? sameAgencyAll.Where(x => x.Month >= seasonStart && x.Month <= seasonEnd).ToList()
                : sameAgencyAll;
            List<PastGivenGroupFareRow> anyAgencySeason = reqMonth > 0
                ? workingManual.Where(x => x.Month >= seasonStart && x.Month <= seasonEnd).ToList()
                : workingManual;

            List<PastGivenGroupFareRow> matchedPool;
            string matchScope;
            if (sameAgencySeason.Count > 0)
            {
                matchedPool = sameAgencySeason;
                matchScope = "Aynı Acente • " + seasonLabel;
            }
            else if (anyAgencySeason.Count > 0)
            {
                matchedPool = anyAgencySeason;
                matchScope = "Aynı Parkur • " + seasonLabel;
            }
            else if (sameAgencyAll.Count > 0)
            {
                matchedPool = sameAgencyAll;
                matchScope = "Aynı Acente • Tüm Yıl";
            }
            else
            {
                matchedPool = workingManual;
                matchScope = "Aynı Parkur • Tüm Yıl";
            }

            List<PastGivenGroupFareRow> exactMonthRows = reqMonth > 0
                ? matchedPool.Where(x => x.Month == reqMonth).ToList()
                : new List<PastGivenGroupFareRow>();

            // Eşleşen manuel referans kayıtlarını ücret ve tarih sırasıyla kaydet
            res.MatchedManualReferenceFares = matchedPool
                .OrderByDescending(x => x.Year)
                .ThenBy(x => x.Month)
                .ThenBy(x => x.Day)
                .Take(12)
                .ToList();
            res.ManualReferenceMatchScope = matchScope;
            res.ManualReferenceMatchCount = matchedPool.Count;

            // Geçmiş manuel kademeleri tespit et (yakın ücretleri %3.5 / 3$ toleransla kümele)
            List<PastGivenGroupFareRow> sortedByFare = matchedPool.OrderBy(x => x.NetBaseYrUnitFare).ToList();
            List<List<PastGivenGroupFareRow>> clusters = new List<List<PastGivenGroupFareRow>>();
            foreach (PastGivenGroupFareRow row in sortedByFare)
            {
                if (clusters.Count == 0)
                {
                    clusters.Add(new List<PastGivenGroupFareRow> { row });
                }
                else
                {
                    List<PastGivenGroupFareRow> lastCluster = clusters[clusters.Count - 1];
                    double clusterAvg = lastCluster.Average(x => x.NetBaseYrUnitFare);
                    double tol = Math.Max(3.0, clusterAvg * 0.035);
                    if (Math.Abs(row.NetBaseYrUnitFare - clusterAvg) <= tol)
                    {
                        lastCluster.Add(row);
                    }
                    else
                    {
                        clusters.Add(new List<PastGivenGroupFareRow> { row });
                    }
                }
            }

            List<PastGivenGroupFareRow> lowCluster = clusters[0];
            List<PastGivenGroupFareRow> highCluster = clusters[clusters.Count - 1];
            bool hasMultiTierHistory = clusters.Count >= 2;

            double pastLowLeg = lowCluster.Average(x => x.NetBaseYrUnitFare);
            double pastHighLeg = hasMultiTierHistory
                ? highCluster.Average(x => x.NetBaseYrUnitFare)
                : Math.Max(pastLowLeg + 6.0, pastLowLeg * 1.08);

            double pastLowJourney = lowCluster.Average(x => x.JourneyBaseYrTotal > 0 ? x.JourneyBaseYrTotal : x.NetBaseYrUnitFare);
            double pastHighJourney = hasMultiTierHistory
                ? highCluster.Average(x => x.JourneyBaseYrTotal > 0 ? x.JourneyBaseYrTotal : x.NetBaseYrUnitFare)
                : pastLowJourney;

            res.ManualReferencePastLowLeg = Math.Round(pastLowLeg, 0, MidpointRounding.AwayFromZero);
            res.ManualReferencePastHighLeg = Math.Round(pastHighLeg, 0, MidpointRounding.AwayFromZero);
            res.ManualReferencePastLowJourney = Math.Round(pastLowJourney, 0, MidpointRounding.AwayFromZero);
            res.ManualReferencePastHighJourney = Math.Round(pastHighJourney, 0, MidpointRounding.AwayFromZero);

            if (!opts.Enabled)
            {
                res.UsedManualReferenceAnchor = false;
                res.ManualReferenceAnchorNote = string.Format(CultureInfo.InvariantCulture,
                    "{0} ({1} kayıt • Geçmiş Toplam Base+YR: {2:0}{3}) — Referans çapası kapalı (bilgi amaçlı)",
                    matchScope, matchedPool.Count, res.ManualReferencePastLowJourney,
                    hasMultiTierHistory ? ("-" + res.ManualReferencePastHighJourney.ToString("0", CultureInfo.InvariantCulture) + " " + res.Currency) : (" " + res.Currency));
                return;
            }

            // Yıllık artış (YoY) uygula (% veya yolculuk toplamı $ olarak bacak mil payına göre)
            double avgLegShare = matchedPool.Average(x => x.MileageSharePct > 0.0 ? (x.MileageSharePct / 100.0) : (1.0 / Math.Max(1, x.SegmentCount)));
            if (avgLegShare < 0.15) avgLegShare = 0.15;
            if (avgLegShare > 1.0) avgLegShare = 1.0;

            double yoyLow;
            double yoyHigh;
            string yoyLabel;
            if (string.Equals(opts.YoYMode, "USD", StringComparison.OrdinalIgnoreCase))
            {
                double legDelta = opts.YoYValue * avgLegShare;
                yoyLow = pastLowLeg + legDelta;
                yoyHigh = pastHighLeg + legDelta;
                yoyLabel = string.Format(CultureInfo.InvariantCulture, "{0:+0.##;-0.##;0}$", opts.YoYValue);
            }
            else
            {
                double mult = 1.0 + (opts.YoYValue / 100.0);
                yoyLow = pastLowLeg * mult;
                yoyHigh = pastHighLeg * mult;
                yoyLabel = string.Format(CultureInfo.InvariantCulture, "{0:+0.#;-0.#;0}%", opts.YoYValue);
            }

            // Güncel doluluk, ikame ve Peak/Bayram etkisi (ölçülü ve şeffaf)
            double demandAdjPct = 0.0;
            List<string> demandTags = new List<string>();
            if (res.IsReligiousHolidayRequest)
            {
                demandAdjPct += 6.0;
                demandTags.Add("Bayram +%6");
            }
            else if (res.IsPeakDate)
            {
                double pkLift = (matchedPeakRule != null && matchedPeakRule.PremiumPct > 0)
                    ? Math.Min(8.0, Math.Max(4.0, Math.Round(matchedPeakRule.PremiumPct * 0.4, 0, MidpointRounding.AwayFromZero)))
                    : 5.0;
                demandAdjPct += pkLift;
                demandTags.Add(string.Format(CultureInfo.InvariantCulture, "Peak +%{0:0}", pkLift));
            }

            if (res.DisplacedRetailSeats > 0 || (res.HasForwardDailyMatch && res.ForwardDailyLfPct >= 75.0))
            {
                demandAdjPct += 3.0;
                demandTags.Add("Yüksek Doluluk/İkame +%3");
            }
            else if (!res.IsPeakDate && !res.IsReligiousHolidayRequest &&
                     (res.HasPastDailyMatch || res.HasPastMonthlyMatch) &&
                     res.ReferenceLfPct > 0 && res.ReferenceLfPct < 65.0 &&
                     (!res.HasForwardDailyMatch || res.ForwardDailyLfPct < 35.0))
            {
                demandAdjPct -= 2.0;
                demandTags.Add("Düşük Doluluk -%2");
            }

            double demandMult = 1.0 + (demandAdjPct / 100.0);
            double finalLow = Math.Max(10.0, Math.Round(yoyLow * demandMult, 0, MidpointRounding.AwayFromZero));
            double finalHigh = Math.Max(finalLow + 5.0, Math.Round(yoyHigh * demandMult, 0, MidpointRounding.AwayFromZero));

            // Birincil önerilen seviye: exact-month geçmişi üst kademedeyse veya Peak/Bayram/İkame varsa HIGH; aksi halde LOW
            double primaryBaseYr = finalLow;
            if (hasMultiTierHistory)
            {
                if (exactMonthRows.Count > 0)
                {
                    double exactAvg = exactMonthRows.Average(x => x.NetBaseYrUnitFare);
                    double midPoint = (pastLowLeg + pastHighLeg) / 2.0;
                    if (exactAvg >= midPoint)
                        primaryBaseYr = finalHigh;
                }
                else if (res.IsPeakDate || res.IsReligiousHolidayRequest || res.DisplacedRetailSeats > 0 || res.ReferenceLfPct >= 88.0)
                {
                    primaryBaseYr = finalHigh;
                }
            }
            else if (res.IsPeakDate || res.IsReligiousHolidayRequest || res.DisplacedRetailSeats > 0)
            {
                primaryBaseYr = Math.Round((finalLow + finalHigh) / 2.0, 0, MidpointRounding.AwayFromZero);
            }

            double roundedTax = Math.Round(res.RouteTaxUsd, 0, MidpointRounding.AwayFromZero);
            res.RouteTaxUsd = roundedTax;
            res.RecommendedLowBaseYr = finalLow;
            res.RecommendedHighBaseYr = finalHigh;
            res.RecommendedLowTotalWithTax = Math.Round(finalLow + roundedTax, 0, MidpointRounding.AwayFromZero);
            res.RecommendedHighTotalWithTax = Math.Round(finalHigh + roundedTax, 0, MidpointRounding.AwayFromZero);

            res.RecommendedTierCount = 2;
            res.Tier1Fare = finalLow;
            res.Tier1TotalWithTax = res.RecommendedLowTotalWithTax;
            res.Tier1Label = hasMultiTierHistory ? "LOW (Geçmiş Alt Kademe Referansı)" : "LOW (Manuel Referans Baz)";
            res.Tier2Fare = finalHigh;
            res.Tier2TotalWithTax = res.RecommendedHighTotalWithTax;
            res.Tier2Label = hasMultiTierHistory ? "HIGH (Geçmiş Üst Kademe Referansı)" : "HIGH (Manuel Referans Üst Band)";
            res.Tier3Fare = null;
            res.Tier3TotalWithTax = null;

            res.PrimaryRecommendedFare = primaryBaseYr;
            res.PrimaryRecommendedBaseYr = primaryBaseYr;
            res.PrimaryRecommendedTotalWithTax = Math.Round(primaryBaseYr + roundedTax, 0, MidpointRounding.AwayFromZero);

            res.UsedManualReferenceAnchor = true;
            res.ManualReferenceYoYAppliedText = demandTags.Count > 0
                ? (yoyLabel + " + " + string.Join(", ", demandTags.ToArray()))
                : yoyLabel;

            string pastRangeTxt = hasMultiTierHistory
                ? string.Format(CultureInfo.InvariantCulture, "{0:0}-{1:0} {2}",
                    res.ManualReferencePastLowJourney, res.ManualReferencePastHighJourney, res.Currency)
                : string.Format(CultureInfo.InvariantCulture, "{0:0} {1}",
                    res.ManualReferencePastLowJourney, res.Currency);

            res.ManualReferenceAnchorNote = string.Format(CultureInfo.InvariantCulture,
                "{0} ({1} kayıt) | Geçmiş Toplam Base+YR: {2} ➔ ({3}) ➔ Önerilen Base+YR: {4:0}-{5:0} {6}",
                matchScope, matchedPool.Count, pastRangeTxt, res.ManualReferenceYoYAppliedText, finalLow, finalHigh, res.Currency);

            res.FormattedTiersSummary = string.Format(CultureInfo.InvariantCulture,
                "LOW: {0:0} {2}  |  HIGH: {1:0} {2} (Vergisiz Base+YR)",
                finalLow, finalHigh, res.Currency);
            res.LowHighCalculationNote = string.Format(CultureInfo.InvariantCulture,
                "⭐ Manuel Series Ref ({0}): LOW {1:0} {3} | HIGH {2:0} {3} (Vergisiz Base+YR)",
                res.ManualReferenceYoYAppliedText, finalLow, finalHigh, res.Currency);

            string anchorPrefix = "⭐ MANUEL REF (" + matchScope + ")";
            if (string.IsNullOrWhiteSpace(res.StrategyBadge))
                res.StrategyBadge = anchorPrefix;
            else if (!res.StrategyBadge.Contains("MANUEL REF"))
                res.StrategyBadge = anchorPrefix + " | " + res.StrategyBadge;
        }

    }
}
