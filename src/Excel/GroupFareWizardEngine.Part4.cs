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
        private static string FormatYmDisplayTurkish(string ym)
        {
            if (string.IsNullOrWhiteSpace(ym) || ym == "-")
                return "-";
            string[] trMonths = new string[]
            {
                "", "Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran",
                "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"
            };
            Match m = Regex.Match(ym.Trim(), @"^(20\d{2})[-/](\d{1,2})$");
            if (m.Success)
            {
                int y = int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture);
                int mo = int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture);
                if (mo >= 1 && mo <= 12)
                    return string.Format(CultureInfo.InvariantCulture, "{0} ({1} {2})", ym, trMonths[mo], y);
            }
            return ym;
        }

        private static void PopulateLegMonthlyBreakdownAndNarrative(
            FareWizardAnalysisResult res,
            List<CompanyFlightMetricRow> routePast,
            List<CompanyFlightMetricRow> routeForward,
            List<PastGivenGroupFareRow> routeGiven,
            int reqMonth,
            int reqYear,
            int fallbackCap)
        {
            if (res == null) return;
            res.RouteMonthlyHistoryAndForwardTable = new List<LegMonthlyPeriodMetric>();
            int pivotYear = reqYear > 0 ? reqYear : DateTime.Today.Year;
            List<PastGivenGroupFareRow> safeGiven = routeGiven ?? new List<PastGivenGroupFareRow>();

            // Havuzdan geçmiş ve ileri tarihli aynı ay verilen grup ücreti ortalamaları
            List<PastGivenGroupFareRow> pastMonthGivenRows = safeGiven
                .Where(x => (reqMonth <= 0 || x.Month == reqMonth) &&
                            ((x.Year > 0 && x.Year < pivotYear) || (x.ParsedFlightDate.HasValue && x.ParsedFlightDate.Value.Year < pivotYear)))
                .ToList();
            if (pastMonthGivenRows.Count == 0 && res.MatchedPastHistoryFares != null && res.MatchedPastHistoryFares.Count > 0)
                pastMonthGivenRows = res.MatchedPastHistoryFares;

            if (pastMonthGivenRows.Count > 0)
            {
                res.PastMonthlyGivenCount = pastMonthGivenRows.Count;
                res.PastMonthlyGivenAvgTotal = Math.Round(pastMonthGivenRows.Average(x => x.GrossTotalUnitFare > 0 ? x.GrossTotalUnitFare : x.GivenUnitFare), 0, MidpointRounding.AwayFromZero);
                res.PastMonthlyGivenAvgBaseYr = Math.Round(pastMonthGivenRows.Average(x => x.NetBaseYrUnitFare), 0, MidpointRounding.AwayFromZero);
            }

            List<PastGivenGroupFareRow> fwMonthGivenRows = safeGiven
                .Where(x => (reqMonth <= 0 || x.Month == reqMonth) &&
                            ((x.Year >= pivotYear) || (x.ParsedFlightDate.HasValue && x.ParsedFlightDate.Value.Year >= pivotYear)))
                .ToList();
            if (fwMonthGivenRows.Count == 0 && res.MatchedFutureGivenFares != null && res.MatchedFutureGivenFares.Count > 0)
                fwMonthGivenRows = res.MatchedFutureGivenFares;

            if (fwMonthGivenRows.Count > 0)
            {
                res.ForwardMonthlyGivenCount = fwMonthGivenRows.Count;
                res.ForwardMonthlyGivenAvgTotal = Math.Round(fwMonthGivenRows.Average(x => x.GrossTotalUnitFare > 0 ? x.GrossTotalUnitFare : x.GivenUnitFare), 0, MidpointRounding.AwayFromZero);
                res.ForwardMonthlyGivenAvgBaseYr = Math.Round(fwMonthGivenRows.Average(x => x.NetBaseYrUnitFare), 0, MidpointRounding.AwayFromZero);
            }

            // 1. Parkurun Geçmiş Dönem Aylık Kırılımları (FLIGHT_YM bazlı)
            if (routePast != null && routePast.Count > 0)
            {
                var pastByYm = routePast
                    .Where(x => x != null && (x.LoadFactorPct > 0 || x.UnitRev > 0))
                    .GroupBy(x => !string.IsNullOrWhiteSpace(x.FlightYm) ? x.FlightYm : "GEÇMİŞ")
                    .OrderByDescending(g => reqMonth > 0 && g.Any(r => r.Month == reqMonth) ? 1 : 0)
                    .ThenBy(g => g.Key)
                    .ToList();

                foreach (var grp in pastByYm)
                {
                    List<CompanyFlightMetricRow> rows = grp.ToList();
                    double rawCap, rawCyc;
                    int realCap = ComputeRealCapacityFromFlightRows(rows, fallbackCap, out rawCap, out rawCyc);
                    double avgLf = Math.Round(rows.Average(x => x.LoadFactorPct), 0, MidpointRounding.AwayFromZero);
                    int sold = (int)Math.Round(realCap * (avgLf / 100.0), MidpointRounding.AwayFromZero);
                    int idle = Math.Max(0, realCap - sold);
                    List<double> revs = rows.Where(x => x.UnitRev > 0).Select(x => x.UnitRev).ToList();
                    double avgRev = revs.Count > 0 ? Math.Round(revs.Average(), 0, MidpointRounding.AwayFromZero) : Math.Round(rows.Average(x => x.UnitRev), 0, MidpointRounding.AwayFromZero);
                    double minRev = revs.Count > 0 ? Math.Round(revs.Min(), 0, MidpointRounding.AwayFromZero) : 0.0;
                    double maxRev = revs.Count > 0 ? Math.Round(revs.Max(), 0, MidpointRounding.AwayFromZero) : 0.0;
                    double grpShare = realCap > 0 ? Math.Round((res.RequestedPax * 100.0) / realCap, 0, MidpointRounding.AwayFromZero) : 0.0;
                    bool isReqM = reqMonth > 0 && rows.Any(r => r.Month == reqMonth);

                    List<PastGivenGroupFareRow> ymGiven = safeGiven
                        .Where(x => string.Equals(x.FlightYm, grp.Key, StringComparison.OrdinalIgnoreCase) ||
                                    (isReqM && x.Month == reqMonth && x.Year < pivotYear))
                        .ToList();

                    res.RouteMonthlyHistoryAndForwardTable.Add(new LegMonthlyPeriodMetric
                    {
                        PeriodCategory = isReqM ? "GEÇMİŞ DÖNEM AYLIK (Talep Ayı)" : "GEÇMİŞ DÖNEM AYLIK",
                        FlightYm = grp.Key,
                        MonthDisplayName = FormatYmDisplayTurkish(grp.Key),
                        FlightRowCount = rows.Count,
                        TotalCycleCount = Math.Max(rows.Count, (int)Math.Round(rawCyc > 0 ? rawCyc : rows.Sum(x => Math.Max(1, x.CycleCount)), MidpointRounding.AwayFromZero)),
                        RealCapacity = realCap,
                        RawCapSum = rawCap,
                        RawCycleSum = rawCyc,
                        AvgLfPct = avgLf,
                        MinLfPct = Math.Round(rows.Min(x => x.LoadFactorPct), 0, MidpointRounding.AwayFromZero),
                        MaxLfPct = Math.Round(rows.Max(x => x.LoadFactorPct), 0, MidpointRounding.AwayFromZero),
                        AvgSoldSeats = sold,
                        AvgEmptySeats = idle,
                        AvgUnitRev = avgRev,
                        MinUnitRev = minRev,
                        MaxUnitRev = maxRev,
                        Currency = res.Currency,
                        PoolGivenCount = ymGiven.Count,
                        PoolAvgTotalFare = ymGiven.Count > 0 ? Math.Round(ymGiven.Average(x => x.GrossTotalUnitFare > 0 ? x.GrossTotalUnitFare : x.GivenUnitFare), 0, MidpointRounding.AwayFromZero) : 0.0,
                        PoolAvgNetBaseYr = ymGiven.Count > 0 ? Math.Round(ymGiven.Average(x => x.NetBaseYrUnitFare), 0, MidpointRounding.AwayFromZero) : 0.0,
                        GroupShareOfCapPct = grpShare,
                        PostGroupProjectedLfPct = Math.Min(100.0, Math.Round(avgLf + grpShare, 0, MidpointRounding.AwayFromZero)),
                        IsRequestedMonth = isReqM
                    });
                }
            }

            // 2. Parkurun İleri Tarihli Aylık Kırılımları (FLIGHT_YM bazlı)
            if (routeForward != null && routeForward.Count > 0)
            {
                var fwByYm = routeForward
                    .Where(x => x != null && (x.LoadFactorPct > 0 || x.UnitRev > 0 || x.Capacity > 0))
                    .GroupBy(x => !string.IsNullOrWhiteSpace(x.FlightYm) ? x.FlightYm : "İLERİ TARİH")
                    .OrderByDescending(g => reqMonth > 0 && g.Any(r => r.Month == reqMonth) ? 1 : 0)
                    .ThenBy(g => g.Key)
                    .ToList();

                foreach (var grp in fwByYm)
                {
                    List<CompanyFlightMetricRow> rows = grp.ToList();
                    double rawCap, rawCyc;
                    int realCap = ComputeRealCapacityFromFlightRows(rows, fallbackCap, out rawCap, out rawCyc);
                    double avgLf = Math.Round(rows.Average(x => x.LoadFactorPct), 0, MidpointRounding.AwayFromZero);
                    int sold = (int)Math.Round(realCap * (avgLf / 100.0), MidpointRounding.AwayFromZero);
                    int rem = Math.Max(0, realCap - sold);
                    List<double> revs = rows.Where(x => x.UnitRev > 0).Select(x => x.UnitRev).ToList();
                    double avgRev = revs.Count > 0 ? Math.Round(revs.Average(), 0, MidpointRounding.AwayFromZero) : Math.Round(rows.Average(x => x.UnitRev), 0, MidpointRounding.AwayFromZero);
                    double minRev = revs.Count > 0 ? Math.Round(revs.Min(), 0, MidpointRounding.AwayFromZero) : 0.0;
                    double maxRev = revs.Count > 0 ? Math.Round(revs.Max(), 0, MidpointRounding.AwayFromZero) : 0.0;
                    double grpShare = realCap > 0 ? Math.Round((res.RequestedPax * 100.0) / realCap, 0, MidpointRounding.AwayFromZero) : 0.0;
                    bool isReqM = reqMonth > 0 && rows.Any(r => r.Month == reqMonth);

                    List<PastGivenGroupFareRow> ymGiven = safeGiven
                        .Where(x => string.Equals(x.FlightYm, grp.Key, StringComparison.OrdinalIgnoreCase) ||
                                    (isReqM && x.Month == reqMonth && x.Year >= pivotYear))
                        .ToList();

                    res.RouteMonthlyHistoryAndForwardTable.Add(new LegMonthlyPeriodMetric
                    {
                        PeriodCategory = isReqM ? "İLERİ TARİHLİ AYLIK (Talep Ayı)" : "İLERİ TARİHLİ AYLIK",
                        FlightYm = grp.Key,
                        MonthDisplayName = FormatYmDisplayTurkish(grp.Key),
                        FlightRowCount = rows.Count,
                        TotalCycleCount = Math.Max(rows.Count, (int)Math.Round(rawCyc > 0 ? rawCyc : rows.Sum(x => Math.Max(1, x.CycleCount)), MidpointRounding.AwayFromZero)),
                        RealCapacity = realCap,
                        RawCapSum = rawCap,
                        RawCycleSum = rawCyc,
                        AvgLfPct = avgLf,
                        MinLfPct = Math.Round(rows.Min(x => x.LoadFactorPct), 0, MidpointRounding.AwayFromZero),
                        MaxLfPct = Math.Round(rows.Max(x => x.LoadFactorPct), 0, MidpointRounding.AwayFromZero),
                        AvgSoldSeats = sold,
                        AvgEmptySeats = rem,
                        AvgUnitRev = avgRev,
                        MinUnitRev = minRev,
                        MaxUnitRev = maxRev,
                        Currency = res.Currency,
                        PoolGivenCount = ymGiven.Count,
                        PoolAvgTotalFare = ymGiven.Count > 0 ? Math.Round(ymGiven.Average(x => x.GrossTotalUnitFare > 0 ? x.GrossTotalUnitFare : x.GivenUnitFare), 0, MidpointRounding.AwayFromZero) : 0.0,
                        PoolAvgNetBaseYr = ymGiven.Count > 0 ? Math.Round(ymGiven.Average(x => x.NetBaseYrUnitFare), 0, MidpointRounding.AwayFromZero) : 0.0,
                        GroupShareOfCapPct = grpShare,
                        PostGroupProjectedLfPct = Math.Min(100.0, Math.Round(avgLf + grpShare, 0, MidpointRounding.AwayFromZero)),
                        IsRequestedMonth = isReqM
                    });
                }
            }

            // 3. Bacak Bazlı Aylık Analiz Anlatımı (Hem Geçmiş Dönem Aylık Hem İleri Tarihli Aylık)
            List<string> mParts = new List<string>();
            if (res.HasPastMonthlyMatch)
            {
                int pCap = res.PastMonthlyRealCapacity > 0 ? res.PastMonthlyRealCapacity : res.AircraftCapacity;
                double pShare = pCap > 0 ? Math.Round((res.RequestedPax * 100.0) / pCap, 0, MidpointRounding.AwayFromZero) : res.CabinBlockSharePct;
                string pPoolPart = res.PastMonthlyGivenCount > 0
                    ? string.Format(CultureInfo.InvariantCulture, " | Havuzda aynı ay verilen {0} grup talebi ort: Toplam {1:0} {2} (Base+YR: {3:0} {2})",
                        res.PastMonthlyGivenCount, res.PastMonthlyGivenAvgTotal, res.Currency, res.PastMonthlyGivenAvgBaseYr)
                    : "";
                mParts.Add(string.Format(
                    CultureInfo.InvariantCulture,
                    "GEÇMİŞ DÖNEM AYLIK ({0} • {1} gün / {2} sefer • CAP/CYCLE={3} Koltuk): Aylık ort. doluluk %{4:0} LF (Min:%{5:0}-Max:%{6:0}), sefer başı ort. {7} dolu / {8} boş (atıl) koltuk; aylık ort. birim gelir (UNIT_REV) {9:0} {10} (Min:{11:0}-Max:{12:0} {10}), {13} PAX talebin aylık kapasite payı: %{14:0}{15}.",
                    FormatYmDisplayTurkish(res.PastMonthlyMatchedYm),
                    res.PastMonthlySampleCount,
                    res.PastMonthlyTotalCycle,
                    pCap,
                    res.PastMonthlyAvgLfPct,
                    res.PastMonthlyMinLfPct,
                    res.PastMonthlyMaxLfPct,
                    res.PastMonthlySoldSeats,
                    res.PastMonthlyIdleSeats,
                    res.PastMonthlyAvgUnitRev,
                    res.Currency,
                    res.PastMonthlyMinUnitRev,
                    res.PastMonthlyMaxUnitRev,
                    res.RequestedPax,
                    pShare,
                    pPoolPart));
            }
            else
            {
                mParts.Add("GEÇMİŞ DÖNEM AYLIK: Bu bacak için geçmiş dönem aylık uçuş raporu kaydı bulunmuyor.");
            }

            if (res.HasForwardMonthlyMatch)
            {
                int fwCap = res.ForwardMonthlyRealCapacity > 0 ? res.ForwardMonthlyRealCapacity : res.AircraftCapacity;
                double fwShare = fwCap > 0 ? Math.Round((res.RequestedPax * 100.0) / fwCap, 0, MidpointRounding.AwayFromZero) : res.CabinBlockSharePct;
                string fwPoolPart = res.ForwardMonthlyGivenCount > 0
                    ? string.Format(CultureInfo.InvariantCulture, " | İleri tarih havuzda verilen {0} talep ort: Toplam {1:0} {2} (Base+YR: {3:0} {2})",
                        res.ForwardMonthlyGivenCount, res.ForwardMonthlyGivenAvgTotal, res.Currency, res.ForwardMonthlyGivenAvgBaseYr)
                    : "";
                mParts.Add(string.Format(
                    CultureInfo.InvariantCulture,
                    "İLERİ TARİHLİ AYLIK ({0} • {1} gün / {2} konma • Kapasite/Konma={3} Koltuk): Güncel aylık ort. doluluk %{4:0} LF (Min:%{5:0}-Max:%{6:0}), sefer başı ort. {7} satılan / {8} kalan boş koltuk; güncel aylık ort. birim gelir {9:0} {10} (Min:{11:0}-Max:{12:0} {10}), {13} PAX grup (%{14:0} pay) sonrası tahmini aylık ort. doluluk: %{15:0}{16}.",
                    FormatYmDisplayTurkish(res.ForwardMonthlyMatchedYm),
                    res.ForwardMonthlySampleCount,
                    res.ForwardMonthlyTotalCycle,
                    fwCap,
                    res.ForwardMonthlyAvgLfPct,
                    res.ForwardMonthlyMinLfPct,
                    res.ForwardMonthlyMaxLfPct,
                    res.ForwardMonthlySoldSeats,
                    res.ForwardMonthlyRemainingSeats,
                    res.ForwardMonthlyAvgUnitRev,
                    res.Currency,
                    res.ForwardMonthlyMinUnitRev,
                    res.ForwardMonthlyMaxUnitRev,
                    res.RequestedPax,
                    fwShare,
                    res.ForwardMonthlyPostGroupLfPct,
                    fwPoolPart));
            }
            else
            {
                mParts.Add("İLERİ TARİHLİ AYLIK: Bu bacak için ileri tarihli aylık uçuş raporu kaydı bulunmuyor.");
            }

            res.MonthlyAnalysisSummaryNarrative = string.Join("  ||  ", mParts.ToArray());
        }

        private static string FormatPoolRowCompactTag(PastGivenGroupFareRow g)
        {
            return FormatPoolRowCompactTagWithDow(g);
        }

        private static string FormatPoolRowCompactTagWithDow(PastGivenGroupFareRow g)
        {
            if (g == null) return "";
            string cat = !string.IsNullOrWhiteSpace(g.GroupCategory) ? g.GroupCategory : RouteMileageAndTaxManager.ClassifyGroupCategoryByClass(g.ResClass);
            string clsPart = !string.IsNullOrWhiteSpace(g.ResClass) ? (cat + ":" + g.ResClass) : cat;
            string stCode = !string.IsNullOrWhiteSpace(g.Status) ? g.Status.Trim().ToUpperInvariant() : "PC";
            string routesPart = !string.IsNullOrWhiteSpace(g.FullRequestRoutes) ? g.FullRequestRoutes : g.MarketSemiRoute;
            string dateWithDow = g.FlightDateText;
            if (g.ParsedFlightDate.HasValue)
            {
                string dowTr = RouteMileageAndTaxManager.GetTurkishDayOfWeekName(g.ParsedFlightDate.Value.DayOfWeek);
                dateWithDow = string.Format(CultureInfo.InvariantCulture, "{0} {1}", g.FlightDateText, dowTr);
            }

            return string.Format(CultureInfo.InvariantCulture,
                "{0} [Statü:{1}] ({2}) [{3}]: {4} PAX @ Toplam:{5:0} {6} ➔ Base+YR:{7:0} {6} (Vergi:{8:0}$ | {9})",
                g.AgencyName,
                stCode,
                clsPart,
                routesPart,
                g.PaxCount,
                g.GrossTotalUnitFare > 0 ? g.GrossTotalUnitFare : g.GivenUnitFare,
                g.Currency,
                g.NetBaseYrUnitFare,
                g.TaxUsd,
                dateWithDow);
        }

        private static string BuildPoolCategoryBreakdownSummary(List<PastGivenGroupFareRow> pool)
        {
            if (pool == null || pool.Count == 0)
                return "-";

            string[] cats = new string[] { "Seri", "Hac/Umre", "Münferit" };
            List<string> parts = new List<string>();
            foreach (string c in cats)
            {
                List<PastGivenGroupFareRow> sub = pool
                    .Where(x => string.Equals(x.GroupCategory, c, StringComparison.OrdinalIgnoreCase))
                    .ToList();
                if (sub.Count > 0)
                {
                    double avgGross = Math.Round(sub.Average(x => x.GrossTotalUnitFare > 0 ? x.GrossTotalUnitFare : x.GivenUnitFare), 0, MidpointRounding.AwayFromZero);
                    double avgNet = Math.Round(sub.Average(x => x.NetBaseYrUnitFare), 0, MidpointRounding.AwayFromZero);
                    string codeHint = c == "Seri" ? " (Sınıf 6)" : (c == "Hac/Umre" ? " (Sınıf G)" : " (Diğer)");
                    parts.Add(string.Format(CultureInfo.InvariantCulture,
                        "{0}{1}: {2} kayıt (Ort.Toplam: {3:0}$ / Base+YR: {4:0}$)",
                        c, codeHint, sub.Count, avgGross, avgNet));
                }
            }

            var stGroups = pool
                .GroupBy(x => !string.IsNullOrWhiteSpace(x.Status) ? x.Status.Trim().ToUpperInvariant() : "PC", StringComparer.OrdinalIgnoreCase)
                .OrderByDescending(g => g.Count())
                .Select(g => string.Format(CultureInfo.InvariantCulture, "{0}:{1}", g.Key, g.Count()))
                .ToList();
            if (stGroups.Count > 0)
            {
                parts.Add("Statüler [" + string.Join(", ", stGroups.ToArray()) + "]");
            }

            return parts.Count > 0 ? string.Join("  |  ", parts.ToArray()) : "-";
        }

        /// <summary>
        /// Madde 2: Semiroute bazlı analiz sonuçlarını Gidiş-Dönüş (Roundtrip: örn. CDGESB-ESBCDG) veya
        /// çok bacaklı bağlantılı yolculuk (örn. MADESB-ESBGYD) bazında birleştirerek Roundtrip Önerilen Ücretler listesini üretir.
        /// </summary>
        public static List<RoundtripFareWizardSummary> BuildRoundtripSummaries(List<FareWizardAnalysisResult> legResults)
        {
            List<RoundtripFareWizardSummary> summaries = new List<RoundtripFareWizardSummary>();
            if (legResults == null || legResults.Count == 0)
                return summaries;

            var grouped = legResults
                .Where(x => x != null)
                .GroupBy(x => x.JourneyGroupId > 0 ? x.JourneyGroupId : x.RowNumber)
                .OrderBy(g => g.Min(x => x.RowNumber))
                .ToList();

            int jSeq = 0;
            foreach (var grp in grouped)
            {
                List<FareWizardAnalysisResult> legs = grp.OrderBy(x => x.RowNumber).ToList();
                if (legs.Count == 0) continue;

                jSeq++;
                FareWizardAnalysisResult first = legs[0];
                List<string> compactLegCodes = legs
                    .Select(x => (x.MarketSemiRoute ?? "").Replace("-", "").Trim())
                    .Where(x => !string.IsNullOrEmpty(x))
                    .ToList();
                string rtCode = string.Join("-", compactLegCodes.ToArray());
                string formattedItin = string.Join(" ➔ ", legs.Select(x => x.MarketSemiRoute).ToArray());

                // Gidiş ve Dönüş bacaklarını ayır
                List<FareWizardAnalysisResult> outLegs = legs
                    .Where(x => (x.LegDirection ?? "").IndexOf("Dönüş", StringComparison.OrdinalIgnoreCase) < 0)
                    .ToList();
                List<FareWizardAnalysisResult> inLegs = legs
                    .Where(x => (x.LegDirection ?? "").IndexOf("Dönüş", StringComparison.OrdinalIgnoreCase) >= 0)
                    .ToList();

                if (outLegs.Count == 0 && legs.Count > 0)
                {
                    outLegs.Add(legs[0]);
                    if (legs.Count > 1 && inLegs.Count == 0)
                        inLegs = legs.Skip(1).ToList();
                }
                else if (legs.Count == 2 && outLegs.Count == 2 && inLegs.Count == 0)
                {
                    outLegs = new List<FareWizardAnalysisResult> { legs[0] };
                    inLegs = new List<FareWizardAnalysisResult> { legs[1] };
                }

                double outLowBaseYr = Math.Round(outLegs.Sum(x => x.RecommendedLowBaseYr > 0 ? x.RecommendedLowBaseYr : x.PrimaryRecommendedBaseYr), 0, MidpointRounding.AwayFromZero);
                double outHighBaseYr = Math.Round(outLegs.Sum(x => x.RecommendedHighBaseYr > 0 ? x.RecommendedHighBaseYr : (x.Tier2Fare ?? x.PrimaryRecommendedBaseYr)), 0, MidpointRounding.AwayFromZero);
                double outBaseYr = outLowBaseYr;
                double outTax = Math.Round(outLegs.Sum(x => x.RouteTaxUsd), 0, MidpointRounding.AwayFromZero);
                double outTot = Math.Round(outBaseYr + outTax, 0, MidpointRounding.AwayFromZero);

                double inLowBaseYr = Math.Round(inLegs.Sum(x => x.RecommendedLowBaseYr > 0 ? x.RecommendedLowBaseYr : x.PrimaryRecommendedBaseYr), 0, MidpointRounding.AwayFromZero);
                double inHighBaseYr = Math.Round(inLegs.Sum(x => x.RecommendedHighBaseYr > 0 ? x.RecommendedHighBaseYr : (x.Tier2Fare ?? x.PrimaryRecommendedBaseYr)), 0, MidpointRounding.AwayFromZero);
                double inBaseYr = inLowBaseYr;
                double inTax = Math.Round(inLegs.Sum(x => x.RouteTaxUsd), 0, MidpointRounding.AwayFromZero);
                double inTot = Math.Round(inBaseYr + inTax, 0, MidpointRounding.AwayFromZero);

                double rtLowBaseYr = Math.Round(legs.Sum(x => x.RecommendedLowBaseYr > 0 ? x.RecommendedLowBaseYr : x.PrimaryRecommendedBaseYr), 0, MidpointRounding.AwayFromZero);
                double rtHighBaseYr = Math.Round(legs.Sum(x => x.RecommendedHighBaseYr > 0 ? x.RecommendedHighBaseYr : (x.Tier2Fare ?? x.PrimaryRecommendedBaseYr)), 0, MidpointRounding.AwayFromZero);
                double rtTier1BaseYr = rtLowBaseYr;
                double rtRecBaseYr = Math.Round(legs.Sum(x => x.PrimaryRecommendedBaseYr > 0 ? x.PrimaryRecommendedBaseYr : x.RecommendedLowBaseYr), 0, MidpointRounding.AwayFromZero);
                if (rtRecBaseYr < rtLowBaseYr) rtRecBaseYr = rtLowBaseYr;
                if (rtHighBaseYr < rtLowBaseYr) rtHighBaseYr = rtLowBaseYr;
                double rtTier3BaseYr = rtHighBaseYr;
                double totTax = Math.Round(legs.Sum(x => x.RouteTaxUsd), 0, MidpointRounding.AwayFromZero);
                double rtLowTotal = Math.Round(rtLowBaseYr + totTax, 0, MidpointRounding.AwayFromZero);
                double rtHighTotal = Math.Round(rtHighBaseYr + totTax, 0, MidpointRounding.AwayFromZero);
                double rtRecTotal = Math.Round(rtRecBaseYr + totTax, 0, MidpointRounding.AwayFromZero);

                bool hasPeak = legs.Any(x => x.IsPeakDate);
                string peakSum = hasPeak
                    ? string.Join(" | ", legs.Where(x => x.IsPeakDate).Select(x => x.MarketSemiRoute + ": " + x.PeakReason).Distinct().ToArray())
                    : "Normal Sezon";

                FareWizardAnalysisResult manualLeg = legs.FirstOrDefault(x => x.UsedManualReferenceAnchor);
                bool usedManual = manualLeg != null;
                string manualSummary = usedManual
                    ? string.Format(CultureInfo.InvariantCulture, "⭐ Manuel Ref ({0}, {1})", manualLeg.ManualReferenceMatchScope, manualLeg.ManualReferenceYoYAppliedText)
                    : (legs.Any(x => x.DisplacedRetailSeats > 0) ? "Yield İkame Modeli" : "Yield Kapasite Modeli");

                string outRouteText = outLegs.Count > 0 ? string.Join("+", outLegs.Select(x => x.MarketSemiRoute).ToArray()) : "-";
                string outDateText = outLegs.Count > 0 ? outLegs[0].FlightDateText : "-";
                string inRouteText = inLegs.Count > 0 ? string.Join("+", inLegs.Select(x => x.MarketSemiRoute).ToArray()) : "-";
                string inDateText = inLegs.Count > 0 ? inLegs[0].FlightDateText : "-";

                string cleanRef = (first.RefNo ?? "").Replace(" (Dönüş)", "").Replace(" (Seg2)", "").Trim();

                summaries.Add(new RoundtripFareWizardSummary
                {
                    JourneyNo = jSeq,
                    SourceExcelRowIndex = first.SourceExcelRowIndex > 0 ? first.SourceExcelRowIndex : first.RowNumber,
                    RefNo = cleanRef,
                    AgencyName = first.AgencyName,
                    RoundtripRouteCode = rtCode,
                    FormattedItinerary = formattedItin,
                    OutboundRoute = outRouteText,
                    OutboundDateText = outDateText,
                    InboundRoute = inRouteText,
                    InboundDateText = inDateText,
                    PaxCount = first.RequestedPax,
                    TotalMiles = legs.Sum(x => x.RouteMiles),
                    HasPeakLeg = hasPeak,
                    PeakSummary = peakSum,
                    UsedManualReferenceAnchor = usedManual,
                    ManualReferenceSummary = manualSummary,
                    OutboundBaseYr = outBaseYr,
                    OutboundLowBaseYr = outLowBaseYr,
                    OutboundHighBaseYr = outHighBaseYr,
                    OutboundTaxUsd = outTax,
                    OutboundTotalWithTax = outTot,
                    InboundBaseYr = inBaseYr,
                    InboundLowBaseYr = inLowBaseYr,
                    InboundHighBaseYr = inHighBaseYr,
                    InboundTaxUsd = inTax,
                    InboundTotalWithTax = inTot,
                    RoundtripLowBaseYr = rtLowBaseYr,
                    RoundtripHighBaseYr = rtHighBaseYr,
                    RoundtripTier1BaseYr = rtTier1BaseYr,
                    RoundtripRecommendedBaseYr = rtRecBaseYr,
                    RoundtripTier3BaseYr = rtTier3BaseYr,
                    TotalTaxUsd = totTax,
                    RoundtripLowTotalWithTax = rtLowTotal,
                    RoundtripHighTotalWithTax = rtHighTotal,
                    RoundtripRecommendedTotalWithTax = rtRecTotal,
                    Currency = first.Currency,
                    StrategySummary = string.Format(CultureInfo.InvariantCulture,
                        "Total Base+YR (Vergisiz): LOW {0:0} | HIGH {1:0} {2} (Önerilen: {3:0} {2}) • {4}",
                        rtLowBaseYr, rtHighBaseYr, first.Currency, rtRecBaseYr, manualSummary),
                    LegResults = legs
                });
            }

            return summaries;
        }

        /// <summary>
        /// Seferlerden bağımsız, sadece taleplerde geçen tekil (Parkur + Talep Edilen Ay) bazında
        /// Geçmiş Dönem Aylık ve İleri Tarihli Aylık verileri tek bir tabloda göstermek için özet listesi üretir.
        /// Örn: BSZ-ESB için 2027 Temmuz, Ağustos ve Eylül aylarında 30 talep geçildiyse,
        /// seferlerden bağımsız olarak sadece Temmuz, Ağustos ve Eylül için toplam 3 satır döndürür.
        /// </summary>
        public static List<UniqueRouteMonthSummary> BuildUniqueRouteMonthSummaries(List<FareWizardAnalysisResult> legResults)
        {
            List<UniqueRouteMonthSummary> list = new List<UniqueRouteMonthSummary>();
            if (legResults == null || legResults.Count == 0)
                return list;

            // Önce parkurları ilk görünme sırasına göre, her parkurun içinde de talep edilen ayları kronolojik sıraya göre grupla
            var routeGroups = legResults
                .Where(x => x != null && !string.IsNullOrWhiteSpace(x.MarketSemiRoute))
                .GroupBy(x => x.MarketSemiRoute.Trim().ToUpperInvariant(), StringComparer.OrdinalIgnoreCase);

            foreach (var rGrp in routeGroups)
            {
                string routeCode = rGrp.Key;

                var monthGroups = rGrp
                    .GroupBy(x =>
                    {
                        if (!string.IsNullOrWhiteSpace(x.FlightYm) && x.FlightYm != "-")
                            return x.FlightYm.Trim();
                        if (x.ParsedFlightDate.HasValue)
                            return x.ParsedFlightDate.Value.ToString("yyyy-MM", CultureInfo.InvariantCulture);
                        return "-";
                    }, StringComparer.OrdinalIgnoreCase)
                    .OrderBy(g => g.Key, StringComparer.OrdinalIgnoreCase)
                    .ToList();

                foreach (var mGrp in monthGroups)
                {
                    FareWizardAnalysisResult rep = mGrp.First();
                    string reqYm = mGrp.Key;
                    int monthNum = rep.ParsedFlightDate.HasValue ? rep.ParsedFlightDate.Value.Month : 0;
                    if (monthNum <= 0 && !string.IsNullOrWhiteSpace(reqYm) && reqYm.Length >= 7)
                    {
                        int parsedM;
                        if (int.TryParse(reqYm.Substring(5, 2), out parsedM))
                            monthNum = parsedM;
                    }

                    string reqMonthDisp = FormatYmDisplayTurkish(reqYm);
                    string pastMonthDisp = FormatYmDisplayTurkish(rep.PastMonthlyMatchedYm);
                    string fwdMonthDisp = FormatYmDisplayTurkish(rep.ForwardMonthlyMatchedYm);

                    List<string> narrParts = new List<string>();
                    if (rep.HasPastMonthlyMatch && rep.PastMonthlyTotalCycle > 0)
                    {
                        int pCap = rep.PastMonthlyRealCapacity > 0 ? rep.PastMonthlyRealCapacity : rep.AircraftCapacity;
                        string poolTxt = rep.PastMonthlyGivenCount > 0
                            ? string.Format(CultureInfo.InvariantCulture, ", havuzda o ay verilen {0} grup ort. Base+YR: {1:0} {2} (Toplam: {3:0} {2})",
                                rep.PastMonthlyGivenCount, rep.PastMonthlyGivenAvgBaseYr, rep.Currency, rep.PastMonthlyGivenAvgTotal)
                            : "";
                        narrParts.Add(string.Format(
                            CultureInfo.InvariantCulture,
                            "Geçmiş Dönem ({0}): {1} sefer, gerçek kapasite {2} koltuk (CAP/CYCLE), sefer başı ort. {3} dolu / {4} boş koltuk, ort. doluluk %{5:0} LF (Min %{6:0}–Max %{7:0}), ort. birim gelir {8:0} {9} ({10:0}–{11:0} {9}){12}",
                            pastMonthDisp, rep.PastMonthlyTotalCycle, pCap,
                            rep.PastMonthlySoldSeats, rep.PastMonthlyIdleSeats,
                            rep.PastMonthlyAvgLfPct, rep.PastMonthlyMinLfPct, rep.PastMonthlyMaxLfPct,
                            rep.PastMonthlyAvgUnitRev, rep.Currency, rep.PastMonthlyMinUnitRev, rep.PastMonthlyMaxUnitRev,
                            poolTxt));
                    }
                    else
                    {
                        narrParts.Add("Geçmiş Dönem: Aylık veri bulunamadı");
                    }

                    if (rep.HasForwardMonthlyMatch && rep.ForwardMonthlyTotalCycle > 0)
                    {
                        int fwCap = rep.ForwardMonthlyRealCapacity > 0 ? rep.ForwardMonthlyRealCapacity : rep.AircraftCapacity;
                        string fwPoolTxt = rep.ForwardMonthlyGivenCount > 0
                            ? string.Format(CultureInfo.InvariantCulture, ", ileri havuzda verilen {0} grup ort. Base+YR: {1:0} {2}",
                                rep.ForwardMonthlyGivenCount, rep.ForwardMonthlyGivenAvgBaseYr, rep.Currency)
                            : "";
                        narrParts.Add(string.Format(
                            CultureInfo.InvariantCulture,
                            "İleri Tarih ({0}): {1} konma, gerçek kapasite {2} koltuk (Kapasite/Konma), sefer başı mevcut {3} satılan / {4} boş koltuk, güncel ort. doluluk %{5:0} LF (Min %{6:0}–Max %{7:0}), güncel birim gelir {8:0} {9} ({10:0}–{11:0} {9}){12}",
                            fwdMonthDisp, rep.ForwardMonthlyTotalCycle, fwCap,
                            rep.ForwardMonthlySoldSeats, rep.ForwardMonthlyRemainingSeats,
                            rep.ForwardMonthlyAvgLfPct, rep.ForwardMonthlyMinLfPct, rep.ForwardMonthlyMaxLfPct,
                            rep.ForwardMonthlyAvgUnitRev, rep.Currency, rep.ForwardMonthlyMinUnitRev, rep.ForwardMonthlyMaxUnitRev,
                            fwPoolTxt));
                    }
                    else
                    {
                        narrParts.Add(string.Format(CultureInfo.InvariantCulture, "İleri Tarih ({0}): İleri tarihli aylık veri bulunamadı", reqMonthDisp));
                    }

                    list.Add(new UniqueRouteMonthSummary
                    {
                        MarketSemiRoute = routeCode,
                        RequestedYm = reqYm,
                        RequestedMonthDisplay = reqMonthDisp,
                        MonthNumber = monthNum,
                        Currency = rep.Currency,
                        HasPastMonthlyMatch = rep.HasPastMonthlyMatch && rep.PastMonthlyTotalCycle > 0,
                        PastMatchedYm = rep.PastMonthlyMatchedYm,
                        PastMatchedMonthDisplay = pastMonthDisp,
                        PastTotalCycle = rep.PastMonthlyTotalCycle,
                        PastRealCapacity = rep.PastMonthlyRealCapacity > 0 ? rep.PastMonthlyRealCapacity : rep.AircraftCapacity,
                        PastSoldSeats = rep.PastMonthlySoldSeats,
                        PastIdleSeats = rep.PastMonthlyIdleSeats,
                        PastAvgLfPct = rep.PastMonthlyAvgLfPct,
                        PastMinLfPct = rep.PastMonthlyMinLfPct,
                        PastMaxLfPct = rep.PastMonthlyMaxLfPct,
                        PastAvgUnitRev = rep.PastMonthlyAvgUnitRev,
                        PastMinUnitRev = rep.PastMonthlyMinUnitRev,
                        PastMaxUnitRev = rep.PastMonthlyMaxUnitRev,
                        PastGivenCount = rep.PastMonthlyGivenCount,
                        PastGivenAvgTotal = rep.PastMonthlyGivenAvgTotal,
                        PastGivenAvgBaseYr = rep.PastMonthlyGivenAvgBaseYr,
                        HasForwardMonthlyMatch = rep.HasForwardMonthlyMatch && rep.ForwardMonthlyTotalCycle > 0,
                        ForwardMatchedYm = rep.ForwardMonthlyMatchedYm,
                        ForwardMatchedMonthDisplay = fwdMonthDisp,
                        ForwardTotalCycle = rep.ForwardMonthlyTotalCycle,
                        ForwardRealCapacity = rep.ForwardMonthlyRealCapacity > 0 ? rep.ForwardMonthlyRealCapacity : rep.AircraftCapacity,
                        ForwardSoldSeats = rep.ForwardMonthlySoldSeats,
                        ForwardRemainingSeats = rep.ForwardMonthlyRemainingSeats,
                        ForwardAvgLfPct = rep.ForwardMonthlyAvgLfPct,
                        ForwardMinLfPct = rep.ForwardMonthlyMinLfPct,
                        ForwardMaxLfPct = rep.ForwardMonthlyMaxLfPct,
                        ForwardAvgUnitRev = rep.ForwardMonthlyAvgUnitRev,
                        ForwardMinUnitRev = rep.ForwardMonthlyMinUnitRev,
                        ForwardMaxUnitRev = rep.ForwardMonthlyMaxUnitRev,
                        ForwardGivenCount = rep.ForwardMonthlyGivenCount,
                        ForwardGivenAvgTotal = rep.ForwardMonthlyGivenAvgTotal,
                        ForwardGivenAvgBaseYr = rep.ForwardMonthlyGivenAvgBaseYr,
                        MonthlyNarrative = string.Join("  ||  ", narrParts.ToArray())
                    });
                }
            }

            return list;
        }

        /// <summary>
        /// Eşleşen uçuş satırlarından:
        /// - Geçmiş veride: CAP / CYCLE
        /// - İleri tarihli veride: Kapasite / Konma
        /// formülüyle sefer başı gerçek uçak kapasitesini (örn. 180, 186, 189, 220, 239 koltuk) hesaplar.
        /// </summary>
        public static int ComputeRealCapacityFromFlightRows(
            List<CompanyFlightMetricRow> rows,
            int fallbackCap,
            out double sumRawCap,
            out double sumRawCycle)
        {
            sumRawCap = 0.0;
            sumRawCycle = 0.0;
            int safeFallback = fallbackCap >= 25 ? fallbackCap : 189;
            if (rows == null || rows.Count == 0)
                return safeFallback;

            foreach (CompanyFlightMetricRow r in rows)
            {
                if (r == null) continue;
                double cyc = r.RawCycleCount > 0 ? r.RawCycleCount : Math.Max(1, r.CycleCount);
                double cap = r.RawTotalCap > 0 ? r.RawTotalCap : (r.Capacity > 0 ? r.Capacity * cyc : safeFallback * cyc);
                if (cap > 0 && cyc > 0)
                {
                    sumRawCap += cap;
                    sumRawCycle += cyc;
                }
            }

            if (sumRawCap > 0 && sumRawCycle > 0)
            {
                double ratio = sumRawCap / sumRawCycle;
                if (ratio >= 25.0 && ratio <= 550.0)
                    return (int)Math.Round(ratio, MidpointRounding.AwayFromZero);
            }

            List<int> validCaps = rows
                .Where(x => x != null && x.Capacity >= 25 && x.Capacity <= 550)
                .Select(x => x.Capacity)
                .ToList();
            if (validCaps.Count > 0)
            {
                int avgCap = (int)Math.Round(validCaps.Average(), MidpointRounding.AwayFromZero);
                sumRawCycle = Math.Max(1.0, rows.Sum(x => Math.Max(1, x.CycleCount)));
                sumRawCap = avgCap * sumRawCycle;
                return avgCap;
            }

            return safeFallback;
        }

        private static string BuildDetailedYieldCommentary(FareWizardAnalysisResult r)
        {
            List<string> lines = new List<string>();
            string cur = string.IsNullOrWhiteSpace(r.Currency) ? "USD" : r.Currency;

            // =================================================================
            // 1. ÖNERİLEN ÜCRET
            // =================================================================
            double showLow = r.JourneyLowBaseYr > 0 ? r.JourneyLowBaseYr : r.RecommendedLowBaseYr;
            double showHigh = r.JourneyHighBaseYr > 0 ? r.JourneyHighBaseYr : r.RecommendedHighBaseYr;
            double showPrimary = r.JourneyPrimaryBaseYr > 0 ? r.JourneyPrimaryBaseYr : (r.PrimaryRecommendedBaseYr > 0 ? r.PrimaryRecommendedBaseYr : showLow);
            string routeFull = !string.IsNullOrWhiteSpace(r.FullJourneyRoutes) ? r.FullJourneyRoutes : r.MarketSemiRoute;

            lines.Add("1. ÖNERİLEN ÜCRET");
            lines.Add(string.Format(CultureInfo.InvariantCulture,
                "   • Total Base+YR (Vergisiz): LOW {0:0} {2} | HIGH {1:0} {2} (Önerilen: {3:0} {2})",
                showLow, showHigh, cur, showPrimary));

            string sourceTag = r.UsedManualReferenceAnchor
                ? string.Format(CultureInfo.InvariantCulture, "Manuel Series Ref ({0}, {1})", r.ManualReferenceMatchScope, r.ManualReferenceYoYAppliedText)
                : (r.DisplacedRetailSeats > 0 ? "Yield İkame Modeli" : "Yield Kapasite Modeli");
            lines.Add(string.Format(CultureInfo.InvariantCulture,
                "   • Parkur: {0} ({1} bacak) — Kaynak: {2}",
                routeFull, Math.Max(1, r.JourneyLegCount), sourceTag));

            // =================================================================
            // 2. KAPASİTE & DOLULUK
            // =================================================================
            lines.Add("2. KAPASİTE & DOLULUK");
            int activeCap = r.PastRealCapacity > 0 ? r.PastRealCapacity : (r.ForwardRealCapacity > 0 ? r.ForwardRealCapacity : r.AircraftCapacity);
            string displacePart = r.DisplacedRetailSeats > 0
                ? string.Format(CultureInfo.InvariantCulture, "İkame: {0} PAX (Marjinal: {1:0} {2})", r.DisplacedRetailSeats, r.MarginalDisplacedSeatFare, cur)
                : "İkame yok (atıl kapasite içinde)";
            lines.Add(string.Format(CultureInfo.InvariantCulture,
                "   • Kapasite & Blok: {0} koltuk ({1} PAX = %{2:0}) | Atıl: {3} koltuk | {4}",
                activeCap, r.RequestedPax, r.CabinBlockSharePct, r.ReferenceIdleSeats, displacePart));

            List<string> flightMetrics = new List<string>();
            if (r.HasPastDailyMatch)
            {
                flightMetrics.Add(string.Format(CultureInfo.InvariantCulture, "Geçen Yıl Gün ({0}): %{1:0} LF, {2:0} {3}",
                    r.PastDailyMatchedDateText, r.PastDailyLfPct, r.PastDailyUnitRev, cur));
            }
            if (r.HasPastMonthlyMatch)
            {
                flightMetrics.Add(string.Format(CultureInfo.InvariantCulture, "Geçen Yıl Ay ({0}): %{1:0} LF, {2:0} {3}",
                    r.PastMonthlyMatchedYm, r.PastMonthlyAvgLfPct, r.PastMonthlyAvgUnitRev, cur));
            }
            if (r.HasPastDowFlightMatch)
            {
                flightMetrics.Add(string.Format(CultureInfo.InvariantCulture, "Aynı Gün ({0}): %{1:0} LF, {2:0} {3}",
                    r.RequestedDayOfWeekName, r.PastDowFlightLfPct, r.PastDowFlightUnitRev, cur));
            }
            if (r.HasForwardDailyMatch)
            {
                flightMetrics.Add(string.Format(CultureInfo.InvariantCulture, "İleri Güncel: %{0:0} LF ({1} boş), {2:0} {3} ➔ Grup Sonrası %{4:0}",
                    r.ForwardDailyLfPct, r.ForwardDailyRemainingSeats, r.ForwardDailyUnitRev, cur, r.PostGroupProjectedLfPct));
            }
            else if (r.HasForwardMonthlyMatch)
            {
                flightMetrics.Add(string.Format(CultureInfo.InvariantCulture, "İleri Ay ({0}): %{1:0} LF, {2:0} {3}",
                    r.ForwardMonthlyMatchedYm, r.ForwardMonthlyAvgLfPct, r.ForwardMonthlyAvgUnitRev, cur));
            }
            lines.Add("   • Uçuş Verisi: " + (flightMetrics.Count > 0 ? string.Join("  |  ", flightMetrics.ToArray()) : "Geçmiş/ileri uçuş verisi yüklenmedi"));

            // =================================================================
            // 3. GEÇMİŞ KIYAS & MANUEL REFERANS
            // =================================================================
            lines.Add("3. GEÇMİŞ KIYAS & MANUEL REFERANS");
            if (!string.IsNullOrWhiteSpace(r.ManualReferenceAnchorNote))
            {
                lines.Add("   • ⭐ Manuel Series Ref: " + r.ManualReferenceAnchorNote);
            }
            else
            {
                lines.Add("   • Manuel Series Ref: Bu parkurda yüklü manuel Series kaydı yok");
            }

            List<string> poolParts = new List<string>();
            if (r.PastDowGivenFaresCount > 0 && r.PastDowGivenAvgNetBaseYr.HasValue)
            {
                poolParts.Add(string.Format(CultureInfo.InvariantCulture, "Aynı Gün ({0}): {1} talep, Ort. Base+YR {2:0} {3}",
                    r.RequestedDayOfWeekName, r.PastDowGivenFaresCount, r.PastDowGivenAvgNetBaseYr.Value, cur));
            }
            if (r.PastGivenAvgNetBaseYr.HasValue && r.PastGivenAvgNetBaseYr.Value > 0)
            {
                int matchCnt = r.MatchedPastGivenFares != null ? r.MatchedPastGivenFares.Count : 0;
                poolParts.Add(string.Format(CultureInfo.InvariantCulture, "Genel Havuz: Ort. Base+YR {0:0} {1} (Brüt {2:0} {1}, {3} eşleşme)",
                    r.PastGivenAvgNetBaseYr.Value, cur, r.PastGivenAvgFare ?? r.PastGivenAvgNetBaseYr.Value, matchCnt));
            }
            if (r.MatchedFutureGivenFares != null && r.MatchedFutureGivenFares.Count > 0)
            {
                double futAvgNet = Math.Round(r.MatchedFutureGivenFares.Average(x => x.NetBaseYrUnitFare), 0, MidpointRounding.AwayFromZero);
                poolParts.Add(string.Format(CultureInfo.InvariantCulture, "İleri Tarih Verilen: {0} talep (Ort. Base+YR {1:0} {2})",
                    r.MatchedFutureGivenFares.Count, futAvgNet, cur));
            }
            if (poolParts.Count > 0)
            {
                lines.Add("   • Havuz & DOW Kıyas: " + string.Join("  |  ", poolParts.ToArray()));
            }
            else
            {
                lines.Add("   • Havuz & DOW Kıyas: Bu parkur/dönem için havuzda geçmiş teklif kaydı yok");
            }

            // =================================================================
            // 4. PEAK, BAYRAM & NOTLAR
            // =================================================================
            lines.Add("4. PEAK, BAYRAM & NOTLAR");
            List<string> riskNotes = new List<string>();
            if (r.IsReligiousHolidayRequest && !string.IsNullOrWhiteSpace(r.HolidayMovementPredictionNote))
            {
                string holDetail = r.HasPastHolidayFlightMatch
                    ? string.Format(CultureInfo.InvariantCulture, " (Geçmiş Bayram Ort: %{0:0} LF, {1:0} {2})", r.PastHolidayAvgLfPct, r.PastHolidayAvgUnitRev, cur)
                    : "";
                riskNotes.Add("Bayram: " + r.HolidayMovementPredictionNote + " | Kıyas: " + r.ShiftedPastHolidayWindowText + holDetail);
            }
            else if (r.PastCalendarDateWasHolidayWarning && !string.IsNullOrWhiteSpace(r.PastCalendarDateHolidayWarningText))
            {
                riskNotes.Add("Bayram Kayması Uyarısı: " + r.PastCalendarDateHolidayWarningText);
            }

            if (r.IsPeakDate)
            {
                riskNotes.Add(string.Format(CultureInfo.InvariantCulture, "Peak Dönemi: {0} ({1}) — yüksek talep koruması aktif", r.PeakReason, r.FlightDateText));
            }

            if (r.HasForwardDailyMatch && r.PostGroupProjectedLfPct > 100.0)
            {
                riskNotes.Add(string.Format(CultureInfo.InvariantCulture, "Kritik Kapasite: Grup sonrası doluluk %{0:0} (kapasite aşımı riski)", r.PostGroupProjectedLfPct));
            }

            if (riskNotes.Count == 0)
            {
                lines.Add("   • Normal sezon — Peak, bayram kayması veya kapasite aşımı uyarısı yok.");
            }
            else
            {
                foreach (string rn in riskNotes)
                {
                    lines.Add("   • " + rn);
                }
            }

            return string.Join("\n", lines.ToArray());
        }

        // =====================================================================
        // 7. ÖRNEK ŞABLON OLUŞTURUCU VE ÇOK SAYFALI RENKLİ EXCEL (.XLSX) RAPOR ÇIKTISI
        // =====================================================================
        public static void CreateSampleInputWorkbooks(
            string targetFolder,
            out string pastReportPath,
            out string forwardReportPath,
            out string agencyRequestPath,
            out string pastGivenFaresPath)
        {
            if (!Directory.Exists(targetFolder))
                Directory.CreateDirectory(targetFolder);

            pastReportPath = Path.Combine(targetFolder, "Ornek_1_Gecmis_Ucus_Verileri_Raporu.csv");
            forwardReportPath = Path.Combine(targetFolder, "Ornek_2_Ileri_Tarihli_Ucus_Raporu.csv");
            agencyRequestPath = Path.Combine(targetFolder, "Ornek_3_Acente_Grup_Talep_Listesi.csv");
            pastGivenFaresPath = Path.Combine(targetFolder, "Ornek_4_Gecen_Sene_Verilen_Grup_Ucretleri.csv");

            StringBuilder sbPast = new StringBuilder();
            sbPast.AppendLine("MARKET_SEMIROUTE;FLIGHT_YM;FLIGHT_YMD;LF;UNIT_REV;LF_L;UNIT_REV_L;PAX;PAX_L;CAP;CAP_L;CYCLE;RASK;NET_YR_REV;KB_GELIR");
            sbPast.AppendLine("CDGESB;202501;20250128;95,8%;139;98,9%;127;181;185;189;188;1;5,2;25246;25246");
            sbPast.AppendLine("CDGESB;202505;20250514;90,0%;150;88,5%;144;170;167;189;189;1;5,1;25500;25500");
            sbPast.AppendLine("CDGESB;202505;20250515;84,0%;142;82,0%;138;159;155;189;189;1;4,8;22578;22578");
            sbPast.AppendLine("CDGESB;202505;20250516;88,0%;148;86,0%;141;166;163;189;189;1;5,0;24568;24568");
            sbPast.AppendLine("ESBCDG;202505;20250521;87,0%;145;85,0%;140;164;161;189;189;1;4,9;23780;23780");
            sbPast.AppendLine("SAWJED;202505;20250518;92,0%;210;90,0%;200;174;170;189;189;1;6,8;36540;36540");
            sbPast.AppendLine("SAWAMS;202506;20250610;72,0%;130;74,0%;128;136;140;189;189;1;4,2;17680;17680");
            File.WriteAllText(pastReportPath, sbPast.ToString(), new UTF8Encoding(true));

            StringBuilder sbFw = new StringBuilder();
            sbFw.AppendLine("MARKET_SEMIROUTE;FLIGHT_YM;FLIGHT_YMD;LF;UNIT_REV;PAX;CAP;CYCLE");
            sbFw.AppendLine("CDGESB;202601;20260128;48,0%;145;91;189;1");
            sbFw.AppendLine("CDGESB;202605;20260514;42,0%;154;79;189;1");
            sbFw.AppendLine("ESBCDG;202605;20260521;38,0%;148;72;189;1");
            sbFw.AppendLine("SAWJED;202605;20260518;55,0%;218;104;189;1");
            sbFw.AppendLine("SAWAMS;202606;20260610;24,0%;128;45;189;1");
            File.WriteAllText(forwardReportPath, sbFw.ToString(), new UTF8Encoding(true));

            StringBuilder sbReq = new StringBuilder();
            sbReq.AppendLine("TALEP_NO;ACENTE_ADI;MARKET_SEMIROUTE;FLIGHT_YMD;PAX;NOTLAR");
            sbReq.AppendLine("REQ-001;EUROJET TRAVEL;CDG-ESB;14.05.2026;30;Paris-Ankara Bahar Grubu");
            sbReq.AppendLine("REQ-002;EUROJET TRAVEL;ESB-CDG;21.05.2026;30;Ankara-Paris Dönüş Grubu");
            sbReq.AppendLine("REQ-003;AL HARAMAIN TUR;SAW-JED;18.05.2026;45;Umre Grubu");
            sbReq.AppendLine("REQ-004;HOLLAND WINGS;SAW-AMS;10.06.2026;25;Leisure Kültür Turu");
            File.WriteAllText(agencyRequestPath, sbReq.ToString(), new UTF8Encoding(true));

            StringBuilder sbGiven = new StringBuilder();
            sbGiven.AppendLine("No;AGT NAME;DEP_DATE_1;FLIGHT_NO_1;DEP_1;ARR_1;CLASS_1;FLIGHT_NO_2;DEP_2;ARR_2;CLASS_2;GİDİŞ DOW;DEP_DATE_2;FLIGHT_NO_3;DEP_3;ARR_3;CLASS_3;FLIGHT_NO_4;DEP_4;ARR_4;CLASS_4;DÖNÜŞ DOW;PAX;Base+YR;Talep No.;Grup PNR;Time Limit");
            sbGiven.AppendLine("1;ANATOLIA TOURS;14.05.2025;VF552;CDG;ESB;6MSTE155;;;;;3;21.05.2025;VF551;ESB;CDG;6MSTE150;;;;;3;25;155;BILEAJ001;PNR001;01.05.2025");
            sbGiven.AppendLine("2;PARIS VOYAGE;16.05.2025;VF552;CDG;ESB;6MSTE152;;;;;5;;;;;;;;;;35;152;SALOAJ002;PNR002;02.05.2025");
            sbGiven.AppendLine("3;HICAZ TURIZM;18.05.2025;VF590;SAW;JED;6MSTE225;;;;;7;;;;;;;;;;40;225;HACAJ004;PNR004;05.05.2025");
            sbGiven.AppendLine("4;TULIP TRAVEL;10.06.2025;VF520;SAW;AMS;6MSTE126;;;;;2;;;;;;;;;;30;126;AMSAJ005;PNR005;25.05.2025");
            sbGiven.AppendLine("5;VIPTOURKEY;24.06.2027;584;TAS;ESB;6MSTE390;3003;ESB;SAW;DSERITAS;4;30.06.2027;583;ESB;TAS;6MSTE390;;;;;3;46;;VIPTA6743230236;;");
            File.WriteAllText(pastGivenFaresPath, sbGiven.ToString(), new UTF8Encoding(true));
        }

        public static void ExportWizardAnalysisToExcelXlsx(
            string filePath,
            List<FareWizardAnalysisResult> results,
            List<PastGivenGroupFareRow> allPastGivenFares,
            List<CompanyFlightMetricRow> pastFlights,
            List<CompanyFlightMetricRow> forwardFlights)
        {
            if (string.IsNullOrWhiteSpace(filePath))
                throw new ArgumentException("Geçerli bir Excel dosya yolu belirtilmedi.");

            string dir = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                Directory.CreateDirectory(dir);

            if (File.Exists(filePath))
                File.Delete(filePath);

            List<FareWizardAnalysisResult> safeResults = results ?? new List<FareWizardAnalysisResult>();
            List<RoundtripFareWizardSummary> rtSummaries = BuildRoundtripSummaries(safeResults);

            using (FileStream fs = new FileStream(filePath, FileMode.Create, FileAccess.Write, FileShare.None))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                WriteZipText(zip, "[Content_Types].xml", BuildWizardContentTypesXml());
                WriteZipText(zip, "_rels/.rels", BuildWizardRootRelsXml());
                WriteZipText(zip, "xl/workbook.xml", BuildWizardWorkbookXml());
                WriteZipText(zip, "xl/_rels/workbook.xml.rels", BuildWizardWorkbookRelsXml());
                WriteZipText(zip, "xl/styles.xml", BuildWizardStylesXml());
                WriteZipText(zip, "xl/worksheets/sheet1.xml", BuildSheetRoundtripSummariesXml(rtSummaries));
                WriteZipText(zip, "xl/worksheets/sheet2.xml", BuildSheet1WizardAnalysisXml(safeResults));
                WriteZipText(zip, "xl/worksheets/sheet3.xml", BuildSheet2PastGivenFaresXml(safeResults, allPastGivenFares ?? new List<PastGivenGroupFareRow>()));
                WriteZipText(zip, "xl/worksheets/sheet4.xml", BuildSheet3RouteComparisonXml(pastFlights ?? new List<CompanyFlightMetricRow>(), forwardFlights ?? new List<CompanyFlightMetricRow>()));
            }
        }

        private static void WriteZipText(ZipArchive zip, string entryName, string content)
        {
            ZipArchiveEntry entry = zip.CreateEntry(entryName, CompressionLevel.Optimal);
            using (Stream s = entry.Open())
            using (StreamWriter sw = new StreamWriter(s, new UTF8Encoding(false)))
            {
                sw.Write(content);
            }
        }

        private static string BuildWizardContentTypesXml()
        {
            return @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">
  <Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>
  <Default Extension=""xml"" ContentType=""application/xml""/>
  <Override PartName=""/xl/workbook.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml""/>
  <Override PartName=""/xl/styles.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml""/>
  <Override PartName=""/xl/worksheets/sheet1.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>
  <Override PartName=""/xl/worksheets/sheet2.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>
  <Override PartName=""/xl/worksheets/sheet3.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>
  <Override PartName=""/xl/worksheets/sheet4.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>
</Types>";
        }

        private static string BuildWizardRootRelsXml()
        {
            return @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"" Target=""xl/workbook.xml""/>
</Relationships>";
        }

        private static string BuildWizardWorkbookXml()
        {
            return @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<workbook xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"" xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">
  <sheets>
    <sheet name=""1_Onerilen_Total_BaseYR"" sheetId=""1"" r:id=""rId1""/>
    <sheet name=""2_Bacak_Bazli_Ucus_Analizi"" sheetId=""2"" r:id=""rId2""/>
    <sheet name=""3_Grup_Ucretleri_Havuzu"" sheetId=""3"" r:id=""rId3""/>
    <sheet name=""4_Parkur_Performans_Ozeti"" sheetId=""4"" r:id=""rId4""/>
  </sheets>
</workbook>";
        }

        private static string BuildWizardWorkbookRelsXml()
        {
            return @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet1.xml""/>
  <Relationship Id=""rId2"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet2.xml""/>
  <Relationship Id=""rId3"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet3.xml""/>
  <Relationship Id=""rId4"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet4.xml""/>
  <Relationship Id=""rId5"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"" Target=""styles.xml""/>
</Relationships>";
        }

        private static string BuildWizardStylesXml()
        {
            return @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<styleSheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">
  <fonts count=""6"">
    <font><sz val=""10""/><color rgb=""FF002554""/><name val=""Segoe UI""/></font>
    <font><b/><sz val=""10""/><color rgb=""FFFFFFFF""/><name val=""Segoe UI""/></font>
    <font><b/><sz val=""10.5""/><color rgb=""FF0E622D""/><name val=""Segoe UI""/></font>
    <font><b/><sz val=""10""/><color rgb=""FF8A5800""/><name val=""Segoe UI""/></font>
    <font><b/><sz val=""10""/><color rgb=""FF96121E""/><name val=""Segoe UI""/></font>
    <font><b/><sz val=""10""/><color rgb=""FF003B7A""/><name val=""Segoe UI""/></font>
  </fonts>
  <fills count=""7"">
    <fill><patternFill patternType=""none""/></fill>
    <fill><patternFill patternType=""gray125""/></fill>
    <fill><patternFill patternType=""solid""><fgColor rgb=""FF002554""/></patternFill></fill>
    <fill><patternFill patternType=""solid""><fgColor rgb=""FFD4F5DF""/></patternFill></fill>
    <fill><patternFill patternType=""solid""><fgColor rgb=""FFFFF3CD""/></patternFill></fill>
    <fill><patternFill patternType=""solid""><fgColor rgb=""FFFFDCE1""/></patternFill></fill>
    <fill><patternFill patternType=""solid""><fgColor rgb=""FFE8F4FD""/></patternFill></fill>
  </fills>
  <borders count=""2"">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style=""thin""><color rgb=""FFD2DEEE""/></left>
      <right style=""thin""><color rgb=""FFD2DEEE""/></right>
      <top style=""thin""><color rgb=""FFD2DEEE""/></top>
      <bottom style=""thin""><color rgb=""FFD2DEEE""/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count=""1"">
    <xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""0""/>
  </cellStyleXfs>
  <cellXfs count=""7"">
    <xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""0"" xfId=""0""/>
    <xf numFmtId=""0"" fontId=""1"" fillId=""2"" borderId=""1"" xfId=""0"" applyFont=""1"" applyFill=""1"" applyBorder=""1"" applyAlignment=""1"">
      <alignment vertical=""center"" wrapText=""1""/>
    </xf>
    <xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""1"" xfId=""0"" applyFont=""1"" applyBorder=""1"" applyAlignment=""1"">
      <alignment vertical=""center""/>
    </xf>
    <xf numFmtId=""0"" fontId=""2"" fillId=""3"" borderId=""1"" xfId=""0"" applyFont=""1"" applyFill=""1"" applyBorder=""1"" applyAlignment=""1"">
      <alignment vertical=""center""/>
    </xf>
    <xf numFmtId=""0"" fontId=""3"" fillId=""4"" borderId=""1"" xfId=""0"" applyFont=""1"" applyFill=""1"" applyBorder=""1"" applyAlignment=""1"">
      <alignment vertical=""center""/>
    </xf>
    <xf numFmtId=""0"" fontId=""4"" fillId=""5"" borderId=""1"" xfId=""0"" applyFont=""1"" applyFill=""1"" applyBorder=""1"" applyAlignment=""1"">
      <alignment vertical=""center""/>
    </xf>
    <xf numFmtId=""0"" fontId=""5"" fillId=""6"" borderId=""1"" xfId=""0"" applyFont=""1"" applyFill=""1"" applyBorder=""1"" applyAlignment=""1"">
      <alignment vertical=""center""/>
    </xf>
  </cellXfs>
</styleSheet>";
        }

        private static string BuildSheetRoundtripSummariesXml(List<RoundtripFareWizardSummary> summaries)
        {
            string[] headers = new string[]
            {
                "Sıra",
                "Talep No",
                "Acente Adı",
                "Parkur Kodu",
                "Tüm Parkurlar (Gidiş ➔ Dönüş)",
                "Gidiş Tarihi",
                "Dönüş Tarihi",
                "PAX",
                "Peak / Bayram Durumu",
                "ÖNERİLEN TOTAL Base+YR (LOW)",
                "ÖNERİLEN TOTAL Base+YR (HIGH)",
                "ÖNERİLEN ANA Base+YR (Vergisiz)",
                "Para Birimi",
                "Fiyat Kaynağı / Referans"
            };

            StringBuilder sb = new StringBuilder();
            sb.Append(@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">
  <sheetViews><sheetView workbookViewId=""0""><pane ySplit=""1"" topLeftCell=""A2"" activePane=""bottomLeft"" state=""frozen""/></sheetView></sheetViews>
  <cols>
    <col min=""1"" max=""2"" width=""12""/>
    <col min=""3"" max=""5"" width=""24""/>
    <col min=""6"" max=""8"" width=""14""/>
    <col min=""9"" max=""9"" width=""26""/>
    <col min=""10"" max=""12"" width=""24""/>
    <col min=""13"" max=""13"" width=""12""/>
    <col min=""14"" max=""14"" width=""34""/>
  </cols>
  <sheetData>");

            sb.Append(@"<row r=""1"" ht=""28"" customHeight=""1"">");
            for (int c = 0; c < headers.Length; c++)
                AppendInlineCell(sb, 1, c, headers[c], 1);
            sb.Append("</row>");

            int rNum = 1;
            foreach (RoundtripFareWizardSummary s in summaries)
            {
                rNum++;
                sb.AppendFormat(CultureInfo.InvariantCulture, @"<row r=""{0}"" ht=""22"" customHeight=""1"">", rNum);
                AppendNumberCell(sb, rNum, 0, s.JourneyNo, 2);
                AppendInlineCell(sb, rNum, 1, s.RefNo, 2);
                AppendInlineCell(sb, rNum, 2, s.AgencyName, 2);
                AppendInlineCell(sb, rNum, 3, s.RoundtripRouteCode, 6);
                AppendInlineCell(sb, rNum, 4, s.FormattedItinerary, 2);
                AppendInlineCell(sb, rNum, 5, s.OutboundDateText, 2);
                AppendInlineCell(sb, rNum, 6, s.InboundDateText, 2);
                AppendNumberCell(sb, rNum, 7, s.PaxCount, 6);
                AppendInlineCell(sb, rNum, 8, s.PeakSummary, s.HasPeakLeg ? 5 : 2);
                AppendNumberCell(sb, rNum, 9, s.RoundtripLowBaseYr, 3);
                AppendNumberCell(sb, rNum, 10, s.RoundtripHighBaseYr, 3);
                AppendNumberCell(sb, rNum, 11, s.RoundtripRecommendedBaseYr, 3);
                AppendInlineCell(sb, rNum, 12, s.Currency, 2);
                AppendInlineCell(sb, rNum, 13, !string.IsNullOrWhiteSpace(s.ManualReferenceSummary) ? s.ManualReferenceSummary : "Yield Modeli", s.UsedManualReferenceAnchor ? 4 : 2);
                sb.Append("</row>");
            }

            string lastColRef = ColIdxToRef(headers.Length - 1) + rNum.ToString(CultureInfo.InvariantCulture);
            sb.AppendFormat(CultureInfo.InvariantCulture, @"</sheetData><autoFilter ref=""A1:{0}""/></worksheet>", lastColRef);
            return sb.ToString();
        }

        private static string BuildSheet1WizardAnalysisXml(List<FareWizardAnalysisResult> results)
        {
            string[] headers = new string[]
            {
                "Sıra",
                "Talep No",
                "Acente Adı",
                "Bacak Parkuru (MARKET_SEMIROUTE)",
                "Tüm Parkurlar",
                "Talep Tarihi (FLIGHT_YMD)",
                "Haftanın Günü (DOW)",
                "Peak Durumu & Bayram Tahmin Notu",
                "Talep PAX",
                "Gerçek Uçak Kapasitesi (CAP/CYCLE - Kapasite/Konma)",
                "Gerçek Kapasiteye Göre Kabin Payı (%)",
                "Geçen Sene Gün LF (%)",
                "Geçen Sene Gün UNIT_REV",
                "Geçen Sene Gün Boş Koltuk (Atıl Kapasite)",
                "Geçen Sene Ay Ort. LF (%)",
                "Geçen Sene Ay Ort. UNIT_REV",
                "İleri Tarih Güncel LF (%)",
                "İleri Tarih Güncel UNIT_REV",
                "İleri Tarih Kalan Koltuk",
                "Atıl Kapasiteden Kullanılan PAX",
                "Münferitten İkame Edilen PAX (Aşım)",
                "Havuz Kategori Kırılımı (Seri / Hac-Umre / Münferit)",
                "Geçmiş Tarihli Verilen Acente Ücretleri (Aynı Gün/Ay)",
                "Geçen Sene Aynı Haftanın Günü (DOW) Verilen Ücretler",
                "Ramazan/Kurban Bayramı Tahmini & Kaydırılmış Bayram Kıyaslaması",
                "İleri Tarihli Verilen Acente Ücretleri",
                "TALEP TOTAL Base+YR (LOW - Vergisiz)",
                "TALEP TOTAL Base+YR (HIGH - Vergisiz)",
                "TALEP ÖNERİLEN ANA Base+YR (Vergisiz)",
                "Para Birimi",
                "Detaylı Analiz Özeti (4 Blok)"
            };

            StringBuilder sb = new StringBuilder();
            sb.Append(@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">
  <sheetViews><sheetView workbookViewId=""0""><pane ySplit=""1"" topLeftCell=""A2"" activePane=""bottomLeft"" state=""frozen""/></sheetView></sheetViews>
  <cols>
    <col min=""1"" max=""2"" width=""10""/>
    <col min=""3"" max=""5"" width=""22""/>
    <col min=""6"" max=""11"" width=""16""/>
    <col min=""12"" max=""21"" width=""18""/>
    <col min=""22"" max=""26"" width=""42""/>
    <col min=""27"" max=""30"" width=""22""/>
    <col min=""31"" max=""31"" width=""95""/>
  </cols>
  <sheetData>");

            sb.Append(@"<row r=""1"" ht=""28"" customHeight=""1"">");
            for (int c = 0; c < headers.Length; c++)
            {
                AppendInlineCell(sb, 1, c, headers[c], 1);
            }
            sb.Append("</row>");

            int rNum = 1;
            foreach (FareWizardAnalysisResult r in results)
            {
                rNum++;
                string peakAndPredictionCell = r.IsReligiousHolidayRequest && !string.IsNullOrWhiteSpace(r.HolidayMovementPredictionNote)
                    ? (r.HolidayMovementPredictionNote + " | " + r.PeakBadgeText)
                    : r.PeakBadgeText;

                string holidayShiftCell = r.IsReligiousHolidayRequest
                    ? (!string.IsNullOrWhiteSpace(r.PastHolidayGivenFaresSummary) && r.PastHolidayGivenFaresSummary != "-"
                        ? r.PastHolidayGivenFaresSummary
                        : r.HolidayMovementPredictionNote)
                    : (r.PastCalendarDateWasHolidayWarning ? r.PastCalendarDateHolidayWarningText : "-");

                double jLow = r.JourneyLowBaseYr > 0 ? r.JourneyLowBaseYr : r.RecommendedLowBaseYr;
                double jHigh = r.JourneyHighBaseYr > 0 ? r.JourneyHighBaseYr : r.RecommendedHighBaseYr;
                double jPrim = r.JourneyPrimaryBaseYr > 0 ? r.JourneyPrimaryBaseYr : r.PrimaryRecommendedBaseYr;

                sb.AppendFormat(CultureInfo.InvariantCulture, @"<row r=""{0}"" ht=""22"" customHeight=""1"">", rNum);
                AppendNumberCell(sb, rNum, 0, r.RowNumber, 2);
                AppendInlineCell(sb, rNum, 1, r.RefNo, 2);
                AppendInlineCell(sb, rNum, 2, r.AgencyName, 2);
                AppendInlineCell(sb, rNum, 3, r.MarketSemiRoute, 6);
                AppendInlineCell(sb, rNum, 4, r.FullJourneyRoutes, 2);
                AppendInlineCell(sb, rNum, 5, r.FlightDateText, 2);
                AppendInlineCell(sb, rNum, 6, r.RequestedDayOfWeekName, 6);
                AppendInlineCell(sb, rNum, 7, peakAndPredictionCell, (r.IsPeakDate || r.IsReligiousHolidayRequest) ? 5 : 2);
                AppendNumberCell(sb, rNum, 8, r.RequestedPax, 6);
                AppendNumberCell(sb, rNum, 9, r.AircraftCapacity, 2);
                AppendNumberCell(sb, rNum, 10, r.CabinBlockSharePct, 2);

                if (r.HasPastDailyMatch)
                {
                    AppendNumberCell(sb, rNum, 11, r.PastDailyLfPct, 2);
                    AppendNumberCell(sb, rNum, 12, r.PastDailyUnitRev, 2);
                    AppendNumberCell(sb, rNum, 13, r.PastDailyIdleSeats, 2);
                }
                else
                {
                    AppendInlineCell(sb, rNum, 11, "-", 2);
                    AppendInlineCell(sb, rNum, 12, "-", 2);
                    AppendInlineCell(sb, rNum, 13, "-", 2);
                }

                if (r.HasPastMonthlyMatch)
                {
                    AppendNumberCell(sb, rNum, 14, r.PastMonthlyAvgLfPct, 2);
                    AppendNumberCell(sb, rNum, 15, r.PastMonthlyAvgUnitRev, 2);
                }
                else
                {
                    AppendInlineCell(sb, rNum, 14, "-", 2);
                    AppendInlineCell(sb, rNum, 15, "-", 2);
                }

                if (r.HasForwardDailyMatch)
                {
                    AppendNumberCell(sb, rNum, 16, r.ForwardDailyLfPct, 2);
                    AppendNumberCell(sb, rNum, 17, r.ForwardDailyUnitRev, 2);
                    AppendNumberCell(sb, rNum, 18, r.ForwardDailyRemainingSeats, 2);
                }
                else
                {
                    AppendInlineCell(sb, rNum, 16, "-", 2);
                    AppendInlineCell(sb, rNum, 17, "-", 2);
                    AppendInlineCell(sb, rNum, 18, "-", 2);
                }

                AppendNumberCell(sb, rNum, 19, r.IdleSeatsUsedByGroup, 2);
                AppendNumberCell(sb, rNum, 20, r.DisplacedRetailSeats, r.DisplacedRetailSeats > 0 ? 4 : 2);
                AppendInlineCell(sb, rNum, 21, r.CategoryBreakdownSummary, 2);
                AppendInlineCell(sb, rNum, 22, r.PastDateGivenFaresSummary, 6);
                AppendInlineCell(sb, rNum, 23, r.PastDowGivenFaresSummary, 6);
                AppendInlineCell(sb, rNum, 24, holidayShiftCell, r.IsReligiousHolidayRequest ? 5 : 2);
                AppendInlineCell(sb, rNum, 25, r.FutureGivenFaresSummary, 2);
                AppendNumberCell(sb, rNum, 26, jLow, 3);
                AppendNumberCell(sb, rNum, 27, jHigh, 3);
                AppendNumberCell(sb, rNum, 28, jPrim, 3);
                AppendInlineCell(sb, rNum, 29, r.Currency, 2);
                AppendInlineCell(sb, rNum, 30, r.YieldCommentary, 2);
                sb.Append("</row>");
            }

            string lastColRef = ColIdxToRef(headers.Length - 1) + rNum.ToString(CultureInfo.InvariantCulture);
            sb.AppendFormat(CultureInfo.InvariantCulture, @"</sheetData><autoFilter ref=""A1:{0}""/></worksheet>", lastColRef);
            return sb.ToString();
        }

        private static string BuildSheet2PastGivenFaresXml(List<FareWizardAnalysisResult> results, List<PastGivenGroupFareRow> allPastGivenFares)
        {
            string[] headers = new string[]
            {
                "Talep No",
                "Acente Adı",
                "Bacak Parkuru (MARKET_SEMIROUTE)",
                "Talepteki Tüm Parkurlar",
                "Grup Kategorisi (6=Seri / G=Hac-Umre / Münferit)",
                "Sınıf (Class)",
                "Uçuş Tarihi (FLIGHT_YMD)",
                "Ay (FLIGHT_YM)",
                "PAX Sayısı",
                "Toplam Kişi Başı Ücret (Vergi Dahil)",
                "Vergi (USD)",
                "Vergisiz Net Ücret (Base+YR)",
                "Para Birimi",
                "Statü",
                "Teklif Tarihi",
                "Notlar"
            };

            HashSet<string> requestedRoutes = new HashSet<string>(
                results.Where(x => x != null && !string.IsNullOrWhiteSpace(x.MarketSemiRoute)).Select(x => x.MarketSemiRoute),
                StringComparer.OrdinalIgnoreCase);

            List<PastGivenGroupFareRow> filtered = allPastGivenFares
                .Where(x => x != null && (requestedRoutes.Count == 0 || requestedRoutes.Contains(x.MarketSemiRoute)))
                .OrderBy(x => x.MarketSemiRoute)
                .ThenByDescending(x => x.ParsedFlightDate ?? DateTime.MinValue)
                .Take(5000)
                .ToList();

            if (filtered.Count == 0)
            {
                filtered = allPastGivenFares.Take(5000).ToList();
            }

            StringBuilder sb = new StringBuilder();
            sb.Append(@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">
  <sheetViews><sheetView workbookViewId=""0""><pane ySplit=""1"" topLeftCell=""A2"" activePane=""bottomLeft"" state=""frozen""/></sheetView></sheetViews>
  <cols>
    <col min=""1"" max=""2"" width=""22""/>
    <col min=""3"" max=""5"" width=""24""/>
    <col min=""6"" max=""16"" width=""18""/>
  </cols>
  <sheetData>");

            sb.Append(@"<row r=""1"" ht=""26"" customHeight=""1"">");
            for (int c = 0; c < headers.Length; c++)
                AppendInlineCell(sb, 1, c, headers[c], 1);
            sb.Append("</row>");

            int rNum = 1;
            foreach (PastGivenGroupFareRow g in filtered)
            {
                rNum++;
                sb.AppendFormat(CultureInfo.InvariantCulture, @"<row r=""{0}"" ht=""20"" customHeight=""1"">", rNum);
                AppendInlineCell(sb, rNum, 0, g.RequestNo, 2);
                AppendInlineCell(sb, rNum, 1, g.AgencyName, 2);
                AppendInlineCell(sb, rNum, 2, g.MarketSemiRoute, 6);
                AppendInlineCell(sb, rNum, 3, !string.IsNullOrWhiteSpace(g.FullRequestRoutes) ? g.FullRequestRoutes : g.MarketSemiRoute, 2);
                AppendInlineCell(sb, rNum, 4, !string.IsNullOrWhiteSpace(g.GroupCategory) ? g.GroupCategory : RouteMileageAndTaxManager.ClassifyGroupCategoryByClass(g.ResClass), 4);
                AppendInlineCell(sb, rNum, 5, g.ResClass, 2);
                AppendInlineCell(sb, rNum, 6, g.FlightDateText, 2);
                AppendInlineCell(sb, rNum, 7, g.FlightYm, 2);
                AppendNumberCell(sb, rNum, 8, g.PaxCount, 2);
                AppendNumberCell(sb, rNum, 9, g.GrossTotalUnitFare > 0 ? g.GrossTotalUnitFare : g.GivenUnitFare, 2);
                AppendNumberCell(sb, rNum, 10, g.TaxUsd, 2);
                AppendNumberCell(sb, rNum, 11, g.NetBaseYrUnitFare, 3);
                AppendInlineCell(sb, rNum, 12, g.Currency, 2);
                AppendInlineCell(sb, rNum, 13, g.Status, 2);
                AppendInlineCell(sb, rNum, 14, g.OfferDateText, 2);
                AppendInlineCell(sb, rNum, 15, g.Notes, 2);
                sb.Append("</row>");
            }

            string lastColRef = ColIdxToRef(headers.Length - 1) + rNum.ToString(CultureInfo.InvariantCulture);
            sb.AppendFormat(CultureInfo.InvariantCulture, @"</sheetData><autoFilter ref=""A1:{0}""/></worksheet>", lastColRef);
            return sb.ToString();
        }

        private static string BuildSheet3RouteComparisonXml(List<CompanyFlightMetricRow> pastFlights, List<CompanyFlightMetricRow> forwardFlights)
        {
            string[] headers = new string[]
            {
                "Veri Kaynağı",
                "Parkur (MARKET_SEMIROUTE)",
                "Ay (FLIGHT_YM)",
                "Kayıt / Sefer Sayısı",
                "Gerçek Kapasite (CAP/CYCLE - Kapasite/Konma)",
                "Ortalama LF (%)",
                "Ortalama UNIT_REV",
                "Min UNIT_REV",
                "Max UNIT_REV",
                "Gerçek Kapasite Bazlı Ort. Dolu Koltuk",
                "Gerçek Kapasite Bazlı Ort. Atıl Kapasite (Boş Koltuk)"
            };

            List<CompanyFlightMetricRow> combined = new List<CompanyFlightMetricRow>();
            if (pastFlights != null) combined.AddRange(pastFlights);
            if (forwardFlights != null) combined.AddRange(forwardFlights);

            var grouped = combined
                .Where(x => x != null && !string.IsNullOrWhiteSpace(x.MarketSemiRoute))
                .GroupBy(x => (x.SourceDataset ?? "PAST") + "|" + x.MarketSemiRoute + "|" + (x.FlightYm ?? ""))
                .OrderBy(g => g.Key)
                .ToList();

            StringBuilder sb = new StringBuilder();
            sb.Append(@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">
  <sheetViews><sheetView workbookViewId=""0""><pane ySplit=""1"" topLeftCell=""A2"" activePane=""bottomLeft"" state=""frozen""/></sheetView></sheetViews>
  <cols>
    <col min=""1"" max=""3"" width=""20""/>
    <col min=""4"" max=""11"" width=""22""/>
  </cols>
  <sheetData>");

            sb.Append(@"<row r=""1"" ht=""26"" customHeight=""1"">");
            for (int c = 0; c < headers.Length; c++)
                AppendInlineCell(sb, 1, c, headers[c], 1);
            sb.Append("</row>");

            int rNum = 1;
            foreach (var grp in grouped)
            {
                List<CompanyFlightMetricRow> list = grp.ToList();
                CompanyFlightMetricRow f = list[0];
                double rawGrpCap, rawGrpCyc;
                int realCap = ComputeRealCapacityFromFlightRows(list, 189, out rawGrpCap, out rawGrpCyc);
                double avgLf = Math.Round(list.Average(x => x.LoadFactorPct), 0, MidpointRounding.AwayFromZero);
                double avgRev = Math.Round(list.Average(x => x.UnitRev), 0, MidpointRounding.AwayFromZero);
                double minRev = Math.Round(list.Min(x => x.UnitRev), 0, MidpointRounding.AwayFromZero);
                double maxRev = Math.Round(list.Max(x => x.UnitRev), 0, MidpointRounding.AwayFromZero);
                int sold = (int)Math.Round(realCap * (avgLf / 100.0), MidpointRounding.AwayFromZero);
                int idle = Math.Max(0, realCap - sold);

                rNum++;
                sb.AppendFormat(CultureInfo.InvariantCulture, @"<row r=""{0}"" ht=""20"" customHeight=""1"">", rNum);
                AppendInlineCell(sb, rNum, 0, f.SourceDataset == "FORWARD" ? "İleri Tarihli (Forward)" : "Geçmiş Gerçekleşen (Past)", 2);
                AppendInlineCell(sb, rNum, 1, f.MarketSemiRoute, 6);
                AppendInlineCell(sb, rNum, 2, f.FlightYm, 2);
                AppendNumberCell(sb, rNum, 3, list.Count, 2);
                AppendNumberCell(sb, rNum, 4, realCap, 6);
                AppendNumberCell(sb, rNum, 5, avgLf, 2);
                AppendNumberCell(sb, rNum, 6, avgRev, 3);
                AppendNumberCell(sb, rNum, 7, minRev, 2);
                AppendNumberCell(sb, rNum, 8, maxRev, 2);
                AppendNumberCell(sb, rNum, 9, sold, 2);
                AppendNumberCell(sb, rNum, 10, idle, 2);
                sb.Append("</row>");
            }

            string lastColRef = ColIdxToRef(headers.Length - 1) + rNum.ToString(CultureInfo.InvariantCulture);
            sb.AppendFormat(CultureInfo.InvariantCulture, @"</sheetData><autoFilter ref=""A1:{0}""/></worksheet>", lastColRef);
            return sb.ToString();
        }

        private static void AppendInlineCell(StringBuilder sb, int rowNumber, int colZeroBased, string value, int styleIdx)
        {
            string cellRef = ColIdxToRef(colZeroBased) + rowNumber.ToString(CultureInfo.InvariantCulture);
            string safe = EscapeXmlText(value ?? "");
            sb.AppendFormat(CultureInfo.InvariantCulture,
                @"<c r=""{0}"" s=""{1}"" t=""inlineStr""><is><t>{2}</t></is></c>",
                cellRef, styleIdx, safe);
        }

        private static void AppendNumberCell(StringBuilder sb, int rowNumber, int colZeroBased, double value, int styleIdx)
        {
            string cellRef = ColIdxToRef(colZeroBased) + rowNumber.ToString(CultureInfo.InvariantCulture);
            long rounded = (long)Math.Round(value, 0, MidpointRounding.AwayFromZero);
            sb.AppendFormat(CultureInfo.InvariantCulture,
                @"<c r=""{0}"" s=""{1}""><v>{2}</v></c>",
                cellRef, styleIdx, rounded.ToString(CultureInfo.InvariantCulture));
        }

        private static string ColIdxToRef(int colIdx)
        {
            int dividend = colIdx + 1;
            string colName = "";
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                colName = Convert.ToChar('A' + modulo) + colName;
                dividend = (dividend - modulo) / 26;
            }
            return colName;
        }

        private static string EscapeXmlText(string s)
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
