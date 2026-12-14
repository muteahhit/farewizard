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
    public class CompanyFlightMetricRow
    {
        public string MarketSemiRoute { get; set; }
        public string Origin { get; set; }
        public string Destination { get; set; }
        public string FlightYm { get; set; }
        public string FlightYmd { get; set; }
        public DateTime? ParsedDate { get; set; }
        public int Year { get; set; }
        public int Month { get; set; }
        public int Day { get; set; }
        public double LoadFactorPct { get; set; }
        public double UnitRev { get; set; }
        public double LfLastYearPct { get; set; }
        public double UnitRevLastYear { get; set; }
        public int SoldPax { get; set; }
        public int PaxLastYear { get; set; }
        public int CycleCount { get; set; }
        public int CycleLastYear { get; set; }
        public double RawTotalCap { get; set; }
        public double RawCycleCount { get; set; }
        public double RawCapLastYear { get; set; }
        public bool HasExplicitCapacity { get; set; }
        public int CapLastYear { get; set; }
        public double Rask { get; set; }
        public double RaskLastYear { get; set; }
        public double NetYrRev { get; set; }
        public double KbGelir { get; set; }
        public string Currency { get; set; }
        public string FlightNo { get; set; }
        public int Capacity { get; set; }
        public string SourceDataset { get; set; }

        public CompanyFlightMetricRow()
        {
            MarketSemiRoute = "";
            Origin = "";
            Destination = "";
            FlightYm = "";
            FlightYmd = "";
            Currency = "USD";
            FlightNo = "";
            CycleCount = 1;
            CycleLastYear = 1;
            RawTotalCap = 0;
            RawCycleCount = 1;
            RawCapLastYear = 0;
            HasExplicitCapacity = false;
            Capacity = 189;
            SourceDataset = "PAST";
        }
    }

    public class PastGivenGroupFareRow
    {
        public string RequestNo { get; set; }
        public string AgencyName { get; set; }
        public string MarketSemiRoute { get; set; }
        public string FullRequestRoutes { get; set; }
        public int SegmentCount { get; set; }
        public string FlightDateText { get; set; }
        public DateTime? ParsedFlightDate { get; set; }
        public string FlightYm { get; set; }
        public int Year { get; set; }
        public int Month { get; set; }
        public int Day { get; set; }
        public int PaxCount { get; set; }
        public double GivenUnitFare { get; set; }
        public double GrossTotalUnitFare { get; set; }
        public double TaxUsd { get; set; }
        public double NetBaseYrUnitFare { get; set; }
        public double TotalAmount { get; set; }
        public string Currency { get; set; }
        public string ResClass { get; set; }
        public string GroupCategory { get; set; }
        public int RouteMiles { get; set; }
        public int TotalJourneyMiles { get; set; }
        public double MileageSharePct { get; set; }
        public string Status { get; set; }
        public string OfferDateText { get; set; }
        public string Notes { get; set; }

        // Manuel Series Referans Takibi (Pusula Series Excel'inden yüklenen yüksek öncelikli referanslar)
        public bool IsManualReference { get; set; }
        public bool IsFareNetBaseYr { get; set; }       // true ise girilen ücret zaten vergisiz Base+YR'dir (vergi tekrar düşülmez)
        public double JourneyBaseYrTotal { get; set; }  // Satırdaki tüm segmentlerin toplam vergisiz Base+YR değeri
        public string SourceLabel { get; set; }         // Örn: "Manuel Series (Dosya.xlsx)" veya "Havuz"

        public PastGivenGroupFareRow()
        {
            RequestNo = "";
            AgencyName = "";
            MarketSemiRoute = "";
            FullRequestRoutes = "";
            SegmentCount = 1;
            FlightDateText = "";
            FlightYm = "";
            Currency = "USD";
            ResClass = "";
            GroupCategory = "Münferit";
            MileageSharePct = 100.0;
            Status = "";
            OfferDateText = "";
            Notes = "";
            IsManualReference = false;
            IsFareNetBaseYr = false;
            JourneyBaseYrTotal = 0.0;
            SourceLabel = "Havuz";
        }
    }

    public class ManualReferencePricingOptions
    {
        public bool Enabled { get; set; }
        public string YoYMode { get; set; }   // "PCT" (yüzde) veya "USD" (yolculuk toplamı USD artış)
        public double YoYValue { get; set; }  // Örn: 3 (%3) veya 10 (+10 USD)

        public ManualReferencePricingOptions()
        {
            Enabled = true;
            YoYMode = "PCT";
            YoYValue = 3.0;
        }

        public static ManualReferencePricingOptions FromConfig(AppConfig cfg)
        {
            if (cfg == null)
                return new ManualReferencePricingOptions();
            return new ManualReferencePricingOptions
            {
                Enabled = cfg.ManualRefAnchorEnabled,
                YoYMode = string.Equals(cfg.ManualRefYoYIncreaseMode, "USD", StringComparison.OrdinalIgnoreCase) ? "USD" : "PCT",
                YoYValue = cfg.ManualRefYoYIncreaseValue
            };
        }
    }

    public class AgencyFareRequestInput
    {
        public int RowNumber { get; set; }
        public int SourceExcelRowIndex { get; set; }
        public int JourneyGroupId { get; set; }
        public string LegDirection { get; set; }
        public string FullJourneyRoutes { get; set; }
        public string RefNo { get; set; }
        public string AgencyName { get; set; }
        public string MarketSemiRoute { get; set; }
        public string FlightDateText { get; set; }
        public DateTime? ParsedFlightDate { get; set; }
        public string FlightYm { get; set; }
        public int RequestedPax { get; set; }
        public string FlightNo { get; set; }
        public string TargetCurrency { get; set; }
        public string Notes { get; set; }

        public AgencyFareRequestInput()
        {
            SourceExcelRowIndex = 0;
            JourneyGroupId = 0;
            LegDirection = "Tek Yön";
            FullJourneyRoutes = "";
            RefNo = "";
            AgencyName = "";
            MarketSemiRoute = "";
            FlightDateText = "";
            FlightYm = "";
            RequestedPax = 30;
            FlightNo = "";
            TargetCurrency = "USD";
            Notes = "";
        }
    }

    public class LegMonthlyPeriodMetric
    {
        public string PeriodCategory { get; set; } // "GEÇMİŞ DÖNEM AYLIK" veya "İLERİ TARİHLİ AYLIK"
        public string FlightYm { get; set; } // Örn: "2025-05" veya "2026-05"
        public string MonthDisplayName { get; set; } // Örn: "Mayıs 2025" veya "Mayıs 2026"
        public int FlightRowCount { get; set; }
        public int TotalCycleCount { get; set; }
        public int RealCapacity { get; set; }
        public double RawCapSum { get; set; }
        public double RawCycleSum { get; set; }
        public double AvgLfPct { get; set; }
        public double MinLfPct { get; set; }
        public double MaxLfPct { get; set; }
        public int AvgSoldSeats { get; set; }
        public int AvgEmptySeats { get; set; }
        public double AvgUnitRev { get; set; }
        public double MinUnitRev { get; set; }
        public double MaxUnitRev { get; set; }
        public string Currency { get; set; }
        public int PoolGivenCount { get; set; }
        public double PoolAvgTotalFare { get; set; }
        public double PoolAvgNetBaseYr { get; set; }
        public double GroupShareOfCapPct { get; set; }
        public double PostGroupProjectedLfPct { get; set; }
        public bool IsRequestedMonth { get; set; }

        public LegMonthlyPeriodMetric()
        {
            PeriodCategory = "";
            FlightYm = "-";
            MonthDisplayName = "-";
            Currency = "USD";
        }
    }

    /// <summary>
    /// Seferlerden bağımsız, sadece taleplerde geçen tekil (Parkur + Talep Edilen Ay) bazında
    /// Geçmiş Dönem Aylık ve İleri Tarihli Aylık verileri özetleyen model.
    /// Örneğin BSZ-ESB için 2027 Temmuz, Ağustos ve Eylül aylarında 30 talep varsa,
    /// seferlerden bağımsız olarak sadece Temmuz, Ağustos ve Eylül için toplam 3 satır üretilir.
    /// </summary>
    public class UniqueRouteMonthSummary
    {
        public string MarketSemiRoute { get; set; }
        public string RequestedYm { get; set; } // Örn: "2027-07"
        public string RequestedMonthDisplay { get; set; } // Örn: "Temmuz 2027"
        public int MonthNumber { get; set; } // 1..12
        public string Currency { get; set; }

        // Geçmiş Dönem Aylık Veriler (Seferlerden Bağımsız)
        public bool HasPastMonthlyMatch { get; set; }
        public string PastMatchedYm { get; set; }
        public string PastMatchedMonthDisplay { get; set; }
        public int PastTotalCycle { get; set; }
        public int PastRealCapacity { get; set; }
        public int PastSoldSeats { get; set; }
        public int PastIdleSeats { get; set; }
        public double PastAvgLfPct { get; set; }
        public double PastMinLfPct { get; set; }
        public double PastMaxLfPct { get; set; }
        public double PastAvgUnitRev { get; set; }
        public double PastMinUnitRev { get; set; }
        public double PastMaxUnitRev { get; set; }
        public int PastGivenCount { get; set; }
        public double PastGivenAvgTotal { get; set; }
        public double PastGivenAvgBaseYr { get; set; }

        // İleri Tarihli Aylık Veriler (Seferlerden Bağımsız)
        public bool HasForwardMonthlyMatch { get; set; }
        public string ForwardMatchedYm { get; set; }
        public string ForwardMatchedMonthDisplay { get; set; }
        public int ForwardTotalCycle { get; set; }
        public int ForwardRealCapacity { get; set; }
        public int ForwardSoldSeats { get; set; }
        public int ForwardRemainingSeats { get; set; }
        public double ForwardAvgLfPct { get; set; }
        public double ForwardMinLfPct { get; set; }
        public double ForwardMaxLfPct { get; set; }
        public double ForwardAvgUnitRev { get; set; }
        public double ForwardMinUnitRev { get; set; }
        public double ForwardMaxUnitRev { get; set; }
        public int ForwardGivenCount { get; set; }
        public double ForwardGivenAvgTotal { get; set; }
        public double ForwardGivenAvgBaseYr { get; set; }

        // Parkur + Ay Bazlı Sözel Anlatım (Seferlerden Bağımsız)
        public string MonthlyNarrative { get; set; }

        public UniqueRouteMonthSummary()
        {
            MarketSemiRoute = "";
            RequestedYm = "-";
            RequestedMonthDisplay = "-";
            Currency = "USD";
            PastMatchedYm = "-";
            PastMatchedMonthDisplay = "-";
            ForwardMatchedYm = "-";
            ForwardMatchedMonthDisplay = "-";
            MonthlyNarrative = "";
        }
    }

    public class FareWizardAnalysisResult
    {
        public int RowNumber { get; set; }
        public int SourceExcelRowIndex { get; set; }
        public int JourneyGroupId { get; set; }
        public string LegDirection { get; set; }
        public string FullJourneyRoutes { get; set; }
        public string RefNo { get; set; }
        public string AgencyName { get; set; }
        public string MarketSemiRoute { get; set; }
        public string FlightDateText { get; set; }
        public DateTime? ParsedFlightDate { get; set; }
        public string FlightYm { get; set; }
        public int RequestedPax { get; set; }
        public int AircraftCapacity { get; set; }
        public string Currency { get; set; }

        // Parkur Uçuş Mili & Vergi (USD) ve Hat Özelinde Peak Durumu
        public int RouteMiles { get; set; }
        public double RouteTaxUsd { get; set; }
        public bool IsPeakDate { get; set; }
        public string PeakReason { get; set; }
        public string PeakBadgeText { get; set; }

        // Geçmiş Yıl Gün Bazlı (FLIGHT_YMD) Verileri
        public bool HasPastDailyMatch { get; set; }
        public string PastDailyMatchType { get; set; }
        public string PastDailyMatchedDateText { get; set; }
        public double PastDailyLfPct { get; set; }
        public double PastDailyUnitRev { get; set; }
        public int PastDailySoldSeats { get; set; }
        public int PastDailyIdleSeats { get; set; }

        // Geçmiş Yıl Ay Bazlı (FLIGHT_YM) Ortalamaları
        public bool HasPastMonthlyMatch { get; set; }
        public string PastMonthlyMatchedYm { get; set; }
        public int PastMonthlySampleCount { get; set; }
        public int PastMonthlyTotalCycle { get; set; }
        public int PastMonthlyRealCapacity { get; set; }
        public double PastMonthlyAvgLfPct { get; set; }
        public double PastMonthlyMinLfPct { get; set; }
        public double PastMonthlyMaxLfPct { get; set; }
        public double PastMonthlyAvgUnitRev { get; set; }
        public double PastMonthlyMinUnitRev { get; set; }
        public double PastMonthlyMaxUnitRev { get; set; }
        public int PastMonthlySoldSeats { get; set; }
        public int PastMonthlyIdleSeats { get; set; }
        public int PastMonthlyGivenCount { get; set; }
        public double PastMonthlyGivenAvgTotal { get; set; }
        public double PastMonthlyGivenAvgBaseYr { get; set; }

        // İleri Tarihli Güncel (Forward) Gün Bazlı Veriler
        public bool HasForwardDailyMatch { get; set; }
        public double ForwardDailyLfPct { get; set; }
        public double ForwardDailyUnitRev { get; set; }
        public int ForwardDailySoldSeats { get; set; }
        public int ForwardDailyRemainingSeats { get; set; }
        public double PostGroupProjectedLfPct { get; set; }

        // İleri Tarihli Güncel (Forward) Ay Bazlı Ortalamalar
        public bool HasForwardMonthlyMatch { get; set; }
        public string ForwardMonthlyMatchedYm { get; set; }
        public int ForwardMonthlySampleCount { get; set; }
        public int ForwardMonthlyTotalCycle { get; set; }
        public int ForwardMonthlyRealCapacity { get; set; }
        public double ForwardMonthlyAvgLfPct { get; set; }
        public double ForwardMonthlyMinLfPct { get; set; }
        public double ForwardMonthlyMaxLfPct { get; set; }
        public double ForwardMonthlyAvgUnitRev { get; set; }
        public double ForwardMonthlyMinUnitRev { get; set; }
        public double ForwardMonthlyMaxUnitRev { get; set; }
        public int ForwardMonthlySoldSeats { get; set; }
        public int ForwardMonthlyRemainingSeats { get; set; }
        public double ForwardMonthlyPostGroupLfPct { get; set; }
        public int ForwardMonthlyGivenCount { get; set; }
        public double ForwardMonthlyGivenAvgTotal { get; set; }
        public double ForwardMonthlyGivenAvgBaseYr { get; set; }
        public List<LegMonthlyPeriodMetric> RouteMonthlyHistoryAndForwardTable { get; set; }
        public string MonthlyAnalysisSummaryNarrative { get; set; }

        // Kapasite & İkame (Yield Management Displacement + Gerçek CAP/CYCLE ve Kapasite/Konma) Hesaplamaları
        public int PastRealCapacity { get; set; }
        public double PastRawCap { get; set; }
        public double PastRawCycle { get; set; }
        public double PastCapacitySharePct { get; set; }
        public int ForwardRealCapacity { get; set; }
        public double ForwardRawCap { get; set; }
        public double ForwardRawCycle { get; set; }
        public double ForwardCapacitySharePct { get; set; }
        public string CapacityFormulaSummary { get; set; }
        public double ReferenceLfPct { get; set; }
        public double ReferenceBaseUnitRev { get; set; }
        public int ReferenceIdleSeats { get; set; }
        public int IdleSeatsUsedByGroup { get; set; }
        public int DisplacedRetailSeats { get; set; }
        public double DisplacementRatioPct { get; set; }
        public double CabinBlockSharePct { get; set; }
        public double MarginalDisplacedSeatFare { get; set; }

        // Havuzdan Eşleşen Acente Ücretleri (Geçmiş vs İleri Tarih + Seri / Hac-Umre / Münferit + Toplam vs Base+YR)
        public string PastDateGivenFaresSummary { get; set; }
        public string PastMonthGivenFaresSummary { get; set; }
        public string FutureGivenFaresSummary { get; set; }
        public string CategoryBreakdownSummary { get; set; }
        public double? PastGivenAvgFare { get; set; }
        public double? PastGivenAvgNetBaseYr { get; set; }
        public List<PastGivenGroupFareRow> MatchedPastGivenFares { get; set; }
        public List<PastGivenGroupFareRow> MatchedPastHistoryFares { get; set; }
        public List<PastGivenGroupFareRow> MatchedFutureGivenFares { get; set; }

        // Geçen Sene Aynı Haftanın Günü (DOW - Day of Week) Analizi (Sömestr / Hafta Sonu Kaymaları İçin)
        public string RequestedDayOfWeekName { get; set; }
        public string PastDowEquivalentDateText { get; set; }
        public bool HasPastDowFlightMatch { get; set; }
        public double PastDowFlightLfPct { get; set; }
        public double PastDowFlightUnitRev { get; set; }
        public int PastDowFlightIdleSeats { get; set; }
        public int PastDowGivenFaresCount { get; set; }
        public double? PastDowGivenAvgFare { get; set; }
        public double? PastDowGivenAvgNetBaseYr { get; set; }
        public string PastDowGivenFaresSummary { get; set; }
        public List<PastGivenGroupFareRow> MatchedPastDowGivenFares { get; set; }

        // Ramazan & Kurban Bayramı Kayma (Hicri Takvim) Algılama, Tahmin Notu ve Kaydırılmış Bayram Kıyaslaması
        public bool IsReligiousHolidayRequest { get; set; }
        public string ReligiousHolidayCode { get; set; }
        public string ReligiousHolidayName { get; set; }
        public string HolidayMovementPredictionNote { get; set; }
        public string ShiftedPastHolidayWindowText { get; set; }
        public bool HasPastHolidayFlightMatch { get; set; }
        public double PastHolidayAvgLfPct { get; set; }
        public double PastHolidayAvgUnitRev { get; set; }
        public int PastHolidayIdleSeats { get; set; }
        public int PastHolidayGivenFaresCount { get; set; }
        public double? PastHolidayGivenAvgFare { get; set; }
        public double? PastHolidayGivenAvgNetBaseYr { get; set; }
        public string PastHolidayGivenFaresSummary { get; set; }
        public List<PastGivenGroupFareRow> MatchedPastHolidayGivenFares { get; set; }
        public bool PastCalendarDateWasHolidayWarning { get; set; }
        public string PastCalendarDateHolidayWarningText { get; set; }

        // Manuel Series Referans Çapası (Geçen yıl manuel yüklenen taleplerden gelen ana referans)
        public bool UsedManualReferenceAnchor { get; set; }
        public string ManualReferenceMatchScope { get; set; }
        public int ManualReferenceMatchCount { get; set; }
        public double ManualReferencePastLowLeg { get; set; }
        public double ManualReferencePastHighLeg { get; set; }
        public double ManualReferencePastLowJourney { get; set; }
        public double ManualReferencePastHighJourney { get; set; }
        public string ManualReferenceYoYAppliedText { get; set; }
        public string ManualReferenceAnchorNote { get; set; }
        public List<PastGivenGroupFareRow> MatchedManualReferenceFares { get; set; }

        // Önerilen Grup Ücretleri (Low = Düşük Adayların Ortalaması, High = Yüksek Adayların Ortalaması)
        public double RecommendedLowBaseYr { get; set; }
        public double RecommendedHighBaseYr { get; set; }
        public double RecommendedLowTotalWithTax { get; set; }
        public double RecommendedHighTotalWithTax { get; set; }
        public string LowHighCalculationNote { get; set; }

        // 1 ila 3 Seviye Ücret Kararı (Hem Vergisiz Base+YR Hem Vergi Dahil Toplam)
        public int RecommendedTierCount { get; set; }
        public double Tier1Fare { get; set; }
        public double Tier1TotalWithTax { get; set; }
        public string Tier1Label { get; set; }
        public double? Tier2Fare { get; set; }
        public double? Tier2TotalWithTax { get; set; }
        public string Tier2Label { get; set; }
        public double? Tier3Fare { get; set; }
        public double? Tier3TotalWithTax { get; set; }
        public string Tier3Label { get; set; }
        public double PrimaryRecommendedFare { get; set; }
        public double PrimaryRecommendedBaseYr { get; set; }
        public double PrimaryRecommendedTotalWithTax { get; set; }
        public int JourneyLegCount { get; set; }
        public double JourneyLowBaseYr { get; set; }
        public double JourneyHighBaseYr { get; set; }
        public double JourneyPrimaryBaseYr { get; set; }
        public string FormattedTiersSummary { get; set; }
        public string TrancheSplitSuggestion { get; set; }
        public string StrategyBadge { get; set; }
        public string YieldCommentary { get; set; }

        public FareWizardAnalysisResult()
        {
            LegDirection = "Tek Yön";
            FullJourneyRoutes = "";
            RefNo = "";
            AgencyName = "";
            MarketSemiRoute = "";
            FlightDateText = "";
            FlightYm = "";
            AircraftCapacity = 189;
            Currency = "USD";
            PeakReason = "";
            PeakBadgeText = "-";
            PastDailyMatchType = "-";
            PastDailyMatchedDateText = "-";
            PastMonthlyMatchedYm = "-";
            ForwardMonthlyMatchedYm = "-";
            RouteMonthlyHistoryAndForwardTable = new List<LegMonthlyPeriodMetric>();
            MonthlyAnalysisSummaryNarrative = "";
            PastDateGivenFaresSummary = "-";
            PastMonthGivenFaresSummary = "-";
            FutureGivenFaresSummary = "-";
            CategoryBreakdownSummary = "-";
            MatchedPastGivenFares = new List<PastGivenGroupFareRow>();
            MatchedPastHistoryFares = new List<PastGivenGroupFareRow>();
            MatchedFutureGivenFares = new List<PastGivenGroupFareRow>();
            RequestedDayOfWeekName = "-";
            PastDowEquivalentDateText = "-";
            PastDowGivenFaresSummary = "-";
            MatchedPastDowGivenFares = new List<PastGivenGroupFareRow>();
            ReligiousHolidayCode = "";
            ReligiousHolidayName = "";
            HolidayMovementPredictionNote = "";
            ShiftedPastHolidayWindowText = "-";
            PastHolidayGivenFaresSummary = "-";
            MatchedPastHolidayGivenFares = new List<PastGivenGroupFareRow>();
            PastCalendarDateHolidayWarningText = "";
            ManualReferenceMatchScope = "";
            ManualReferenceYoYAppliedText = "";
            ManualReferenceAnchorNote = "";
            MatchedManualReferenceFares = new List<PastGivenGroupFareRow>();
            JourneyLegCount = 1;
            Tier1Label = "";
            Tier2Label = "";
            Tier3Label = "";
            FormattedTiersSummary = "";
            TrancheSplitSuggestion = "";
            StrategyBadge = "";
            YieldCommentary = "";
        }
    }

    public class RoundtripFareWizardSummary
    {
        public int JourneyNo { get; set; }
        public int SourceExcelRowIndex { get; set; }
        public string RefNo { get; set; }
        public string AgencyName { get; set; }
        public string RoundtripRouteCode { get; set; }
        public string FormattedItinerary { get; set; }
        public string OutboundRoute { get; set; }
        public string OutboundDateText { get; set; }
        public string InboundRoute { get; set; }
        public string InboundDateText { get; set; }
        public int PaxCount { get; set; }
        public int TotalMiles { get; set; }
        public bool HasPeakLeg { get; set; }
        public string PeakSummary { get; set; }
        public bool UsedManualReferenceAnchor { get; set; }
        public string ManualReferenceSummary { get; set; }
        public double OutboundBaseYr { get; set; }
        public double OutboundLowBaseYr { get; set; }
        public double OutboundHighBaseYr { get; set; }
        public double OutboundTaxUsd { get; set; }
        public double OutboundTotalWithTax { get; set; }
        public double InboundBaseYr { get; set; }
        public double InboundLowBaseYr { get; set; }
        public double InboundHighBaseYr { get; set; }
        public double InboundTaxUsd { get; set; }
        public double InboundTotalWithTax { get; set; }
        public double RoundtripLowBaseYr { get; set; }
        public double RoundtripHighBaseYr { get; set; }
        public double RoundtripTier1BaseYr { get; set; }
        public double RoundtripRecommendedBaseYr { get; set; }
        public double RoundtripTier3BaseYr { get; set; }
        public double TotalTaxUsd { get; set; }
        public double RoundtripLowTotalWithTax { get; set; }
        public double RoundtripHighTotalWithTax { get; set; }
        public double RoundtripRecommendedTotalWithTax { get; set; }
        public string Currency { get; set; }
        public string StrategySummary { get; set; }
        public List<FareWizardAnalysisResult> LegResults { get; set; }

        public RoundtripFareWizardSummary()
        {
            RefNo = "";
            AgencyName = "";
            RoundtripRouteCode = "";
            FormattedItinerary = "";
            OutboundRoute = "-";
            OutboundDateText = "-";
            InboundRoute = "-";
            InboundDateText = "-";
            PeakSummary = "-";
            ManualReferenceSummary = "";
            Currency = "USD";
            StrategySummary = "";
            LegResults = new List<FareWizardAnalysisResult>();
        }
    }

    /// <summary>
    /// AJet Grup Ücreti Çalışma Sihirbazı (Yield Management & EMSR Karar Destek Motoru).
    /// Geçmiş gerçekleşen uçuş verileri (MARKET_SEMIROUTE, FLIGHT_YM, FLIGHT_YMD, LF, UNIT_REV),
    /// ileri tarihli uçuş verileri, geçen sene verilen acente grup ücretleri ve acente talep Excel'ini
    /// birleştirerek 189 koltuk bazlı atıl kapasite, koltuk ikame maliyeti (displacement cost),
    /// gün/ay bazlı trend analizi ve 1-3 seviye kademeli grup ücreti hesaplar.
    /// </summary>
    public static partial class GroupFareWizardEngine
    {
        public const int DefaultAircraftSeats = 189;

        public static string GetDataDirectory()
        {
            string dir = Path.Combine(AppConfig.AppBaseDir, "data");
            if (!Directory.Exists(dir))
                Directory.CreateDirectory(dir);
            return dir;
        }

        public static string PastFlightsCacheFilePath
        {
            get { return Path.Combine(GetDataDirectory(), "wizard_past_flights.tsv"); }
        }

        public static string ForwardFlightsCacheFilePath
        {
            get { return Path.Combine(GetDataDirectory(), "wizard_future_flights.tsv"); }
        }

        public static string PastGivenFaresCacheFilePath
        {
            get { return Path.Combine(GetDataDirectory(), "wizard_past_given_fares.tsv"); }
        }

        public static string ManualSeriesRefsCacheFilePath
        {
            get { return Path.Combine(GetDataDirectory(), "wizard_manual_series_refs.tsv"); }
        }

        // =====================================================================
        // 1. PARKUR (MARKET_SEMIROUTE), TARİH (FLIGHT_YMD / YM) VE SAYI NORMALİZASYONU
        // =====================================================================
        private static bool IsUpperAscii(char c)
        {
            return c >= 'A' && c <= 'Z';
        }

        public static string NormalizeMarketSemiRoute(string raw)
        {
            if (string.IsNullOrEmpty(raw))
                return "";

            // Fast-path: Zaten "CDG-ESB" formatındaysa 0 Regex / 0 tahsis ile anında döndür
            if (raw.Length == 7 && raw[3] == '-' &&
                IsUpperAscii(raw[0]) && IsUpperAscii(raw[1]) && IsUpperAscii(raw[2]) &&
                IsUpperAscii(raw[4]) && IsUpperAscii(raw[5]) && IsUpperAscii(raw[6]))
            {
                return raw;
            }

            // Fast-path: "CDGESB" (6 büyük harf bitişik)
            if (raw.Length == 6 &&
                IsUpperAscii(raw[0]) && IsUpperAscii(raw[1]) && IsUpperAscii(raw[2]) &&
                IsUpperAscii(raw[3]) && IsUpperAscii(raw[4]) && IsUpperAscii(raw[5]))
            {
                return raw.Substring(0, 3) + "-" + raw.Substring(3, 3);
            }

            if (string.IsNullOrWhiteSpace(raw))
                return "";

            string s = raw.Trim().ToUpperInvariant()
                .Replace("İ", "I").Replace("ı", "I")
                .Replace("Ş", "S").Replace("Ğ", "G")
                .Replace("Ü", "U").Replace("Ö", "O").Replace("Ç", "C");

            if (s.Length == 7 && s[3] == '-' &&
                IsUpperAscii(s[0]) && IsUpperAscii(s[1]) && IsUpperAscii(s[2]) &&
                IsUpperAscii(s[4]) && IsUpperAscii(s[5]) && IsUpperAscii(s[6]))
            {
                return s;
            }

            if (s.Length == 6 &&
                IsUpperAscii(s[0]) && IsUpperAscii(s[1]) && IsUpperAscii(s[2]) &&
                IsUpperAscii(s[3]) && IsUpperAscii(s[4]) && IsUpperAscii(s[5]))
            {
                return s.Substring(0, 3) + "-" + s.Substring(3, 3);
            }

            // Örn: "CDGESB-ESBCDG" veya "MADESB-ESBGYD" (başta 6 harfli parkur varsa ilk bacağı al)
            Match mSixLead = Regex.Match(s, @"^([A-Z]{3})([A-Z]{3})\s*[-/_|➔>→\s]");
            if (mSixLead.Success)
            {
                return mSixLead.Groups[1].Value + "-" + mSixLead.Groups[2].Value;
            }

            // Örn: "CDG-ESB", "CDG - ESB", "CDG/ESB", "CDG > ESB", "CDG ESB"
            Match mSep = Regex.Match(s, @"\b([A-Z]{3})\s*[-/_>→➔\s]+\s*([A-Z]{3})\b");
            if (mSep.Success)
            {
                return mSep.Groups[1].Value + "-" + mSep.Groups[2].Value;
            }

            return s;
        }

        /// <summary>
        /// Bir metin içindeki tekil veya çoklu parkurları ("CDGESB-ESBCDG", "MADESB-ESBGYD", "CDG-ESB / ESB-CDG", "VKO-ESB ➔ ESB-VKO")
        /// sıralı semiroute listesi ("CDG-ESB", "ESB-CDG") olarak çıkarır.
        /// </summary>
        public static List<string> ExtractAllSemiRoutesFromText(string raw)
        {
            List<string> routes = new List<string>();
            if (string.IsNullOrWhiteSpace(raw))
                return routes;

            string s = raw.Trim().ToUpperInvariant()
                .Replace("İ", "I").Replace("ı", "I")
                .Replace("Ş", "S").Replace("Ğ", "G")
                .Replace("Ü", "U").Replace("Ö", "O").Replace("Ç", "C");

            // 1. Örn: "CDGESB-ESBCDG", "MADESB-ESBGYD", "CDGESB/ESBCDG" (6 harfli bitişik parkur çiftleri)
            MatchCollection mSixes = Regex.Matches(s, @"\b([A-Z]{3})([A-Z]{3})\b");
            if (mSixes.Count > 0)
            {
                foreach (Match m in mSixes)
                {
                    string token = m.Value;
                    if (token == "MARKET" || token == "FLIGHT" || token == "SECTOR" || token == "RETURN" || token == "DEPART")
                        continue;
                    routes.Add(m.Groups[1].Value + "-" + m.Groups[2].Value);
                }
                if (routes.Count > 0)
                    return routes;
            }

            // 2. Örn: "CDG-ESB ➔ ESB-CDG", "CDG-ESB / ESB-CDG", "MAD-ESB | ESB-GYD"
            MatchCollection mPairs = Regex.Matches(s, @"\b([A-Z]{3})\s*[-/_>→➔]\s*([A-Z]{3})\b");
            if (mPairs.Count > 0)
            {
                foreach (Match m in mPairs)
                {
                    routes.Add(m.Groups[1].Value + "-" + m.Groups[2].Value);
                }
                return routes;
            }

            string single = NormalizeMarketSemiRoute(s);
            if (!string.IsNullOrWhiteSpace(single) && Regex.IsMatch(single, @"^[A-Z]{3}-[A-Z]{3}$"))
            {
                routes.Add(single);
            }
            return routes;
        }

        public static void SplitSemiRoute(string semiRoute, out string origin, out string destination)
        {
            origin = "";
            destination = "";
            string norm = NormalizeMarketSemiRoute(semiRoute);
            int dash = norm.IndexOf('-');
            if (dash == 3 && norm.Length >= 7)
            {
                origin = norm.Substring(0, 3);
                destination = norm.Substring(4, 3);
            }
        }

        public static bool TryParseFlexibleDate(string raw, out DateTime parsedDate)
        {
            parsedDate = DateTime.MinValue;
            if (string.IsNullOrWhiteSpace(raw))
                return false;

            string s = raw.Trim();

            // Hızlı ASCII Yolu 1: "dd/MM/yyyy" veya "dd.MM.yyyy" veya "dd-MM-yyyy" (opsiyonel saat ile)
            if (s.Length >= 10 && (s.Length == 10 || s[10] == ' ' || s[10] == 'T') &&
                (s[2] == '/' || s[2] == '.' || s[2] == '-') &&
                (s[5] == '/' || s[5] == '.' || s[5] == '-'))
            {
                int d = (s[0] - '0') * 10 + (s[1] - '0');
                int m = (s[3] - '0') * 10 + (s[4] - '0');
                int y = (s[6] - '0') * 1000 + (s[7] - '0') * 100 + (s[8] - '0') * 10 + (s[9] - '0');
                if (y >= 1990 && y <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= DateTime.DaysInMonth(y, m))
                {
                    parsedDate = new DateTime(y, m, d);
                    return true;
                }
            }

            // Hızlı ASCII Yolu 2: "yyyy-MM-dd" veya "yyyy/MM/dd" veya "yyyy.MM.dd" (opsiyonel saat ile)
            if (s.Length >= 10 && (s.Length == 10 || s[10] == ' ' || s[10] == 'T') &&
                (s[4] == '-' || s[4] == '/' || s[4] == '.') &&
                (s[7] == '-' || s[7] == '/' || s[7] == '.'))
            {
                int y = (s[0] - '0') * 1000 + (s[1] - '0') * 100 + (s[2] - '0') * 10 + (s[3] - '0');
                int m = (s[5] - '0') * 10 + (s[6] - '0');
                int d = (s[8] - '0') * 10 + (s[9] - '0');
                if (y >= 1990 && y <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= DateTime.DaysInMonth(y, m))
                {
                    parsedDate = new DateTime(y, m, d);
                    return true;
                }
            }

            // 1. 8 haneli bitişik sayı: YYYYMMDD (Örn: 20250514 -> 14.05.2025)
            if (s.Length == 8 && s[0] >= '0' && s[0] <= '9')
            {
                if (DateTime.TryParseExact(s, "yyyyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, out parsedDate))
                    return true;
                if (DateTime.TryParseExact(s, "ddMMyyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out parsedDate))
                    return true;
            }

            // 2. Excel OADate sayısal tarih kontrolü (Örn: 45791 -> 14.05.2025)
            double oaVal;
            if (double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out oaVal) &&
                oaVal >= 30000 && oaVal <= 80000)
            {
                try
                {
                    parsedDate = DateTime.FromOADate(oaVal).Date;
                    return true;
                }
                catch { }
            }

            // 3. Saat kısmı varsa sadece tarih kısmını da dene
            string datePartOnly = s.Split(' ')[0].Trim();
            string[] exactFormats = new string[]
            {
                "dd/MM/yyyy", "d/M/yyyy", "dd.MM.yyyy", "d.M.yyyy",
                "dd-MM-yyyy", "d-M-yyyy", "yyyy-MM-dd", "yyyy/MM/dd", "yyyy.MM.dd",
                "yyyyMMdd", "dd/MM/yy", "dd.MM.yy", "d.M.yy", "d/M/yy",
                "MM/dd/yyyy", "M/d/yyyy"
            };

            if (DateTime.TryParseExact(datePartOnly, exactFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out parsedDate))
            {
                parsedDate = parsedDate.Date;
                return true;
            }

            if (DateTime.TryParse(s, new CultureInfo("tr-TR"), DateTimeStyles.None, out parsedDate))
            {
                parsedDate = parsedDate.Date;
                return true;
            }

            if (DateTime.TryParse(s, CultureInfo.InvariantCulture, DateTimeStyles.None, out parsedDate))
            {
                parsedDate = parsedDate.Date;
                return true;
            }

            return false;
        }

        public static string NormalizeFlightYm(string rawYm, DateTime? fallbackDate, out int year, out int month)
        {
            year = 0;
            month = 0;

            if (!string.IsNullOrWhiteSpace(rawYm))
            {
                string s = rawYm.Trim();

                // Hızlı ASCII Yolu: "2025-05" veya "202505"
                if (s.Length == 7 && s[4] == '-' && s[0] == '2' && s[1] == '0')
                {
                    int y = (s[0] - '0') * 1000 + (s[1] - '0') * 100 + (s[2] - '0') * 10 + (s[3] - '0');
                    int m = (s[5] - '0') * 10 + (s[6] - '0');
                    if (y >= 2000 && y <= 2099 && m >= 1 && m <= 12)
                    {
                        year = y;
                        month = m;
                        return s;
                    }
                }
                if (s.Length == 6 && s[0] == '2' && s[1] == '0')
                {
                    int y = (s[0] - '0') * 1000 + (s[1] - '0') * 100 + (s[2] - '0') * 10 + (s[3] - '0');
                    int m = (s[4] - '0') * 10 + (s[5] - '0');
                    if (y >= 2000 && y <= 2099 && m >= 1 && m <= 12)
                    {
                        year = y;
                        month = m;
                        return string.Format(CultureInfo.InvariantCulture, "{0:D4}-{1:D2}", year, month);
                    }
                }

                // Örn: "202505" (YYYYMM)
                Match m6 = Regex.Match(s, @"^(20\d{2})(0[1-9]|1[0-2])$");
                if (m6.Success)
                {
                    year = int.Parse(m6.Groups[1].Value, CultureInfo.InvariantCulture);
                    month = int.Parse(m6.Groups[2].Value, CultureInfo.InvariantCulture);
                    return string.Format(CultureInfo.InvariantCulture, "{0:D4}-{1:D2}", year, month);
                }

                // Örn: "2025-05", "2025/05", "2025.05", "2025-5"
                Match mYm = Regex.Match(s, @"^(20\d{2})[-/._\s](0?[1-9]|1[0-2])$");
                if (mYm.Success)
                {
                    year = int.Parse(mYm.Groups[1].Value, CultureInfo.InvariantCulture);
                    month = int.Parse(mYm.Groups[2].Value, CultureInfo.InvariantCulture);
                    return string.Format(CultureInfo.InvariantCulture, "{0:D4}-{1:D2}", year, month);
                }

                // Örn: "05/2025", "05.2025", "5/2025"
                Match mMy = Regex.Match(s, @"^(0?[1-9]|1[0-2])[-/._\s](20\d{2})$");
                if (mMy.Success)
                {
                    month = int.Parse(mMy.Groups[1].Value, CultureInfo.InvariantCulture);
                    year = int.Parse(mMy.Groups[2].Value, CultureInfo.InvariantCulture);
                    return string.Format(CultureInfo.InvariantCulture, "{0:D4}-{1:D2}", year, month);
                }

                // Sadece ay numarası yazılmışsa ("5" veya "05")
                int onlyM;
                if (int.TryParse(s, out onlyM) && onlyM >= 1 && onlyM <= 12)
                {
                    month = onlyM;
                    year = fallbackDate.HasValue ? fallbackDate.Value.Year : DateTime.Now.Year;
                    return string.Format(CultureInfo.InvariantCulture, "{0:D4}-{1:D2}", year, month);
                }
            }

            if (fallbackDate.HasValue)
            {
                year = fallbackDate.Value.Year;
                month = fallbackDate.Value.Month;
                return string.Format(CultureInfo.InvariantCulture, "{0:D4}-{1:D2}", year, month);
            }

            return "";
        }

        public static double ParseFlexibleDouble(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw))
                return 0.0;

            string s = raw.Trim();
            double fastVal;
            if (s.IndexOf(',') < 0 && double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out fastVal))
                return fastVal;

            string cleaned = Regex.Replace(s, @"[^\d.,\-]", "");
            if (string.IsNullOrWhiteSpace(cleaned) || cleaned == "-" || cleaned == "." || cleaned == ",")
                return 0.0;

            // Hem nokta hem virgül varsa sonuncusu ondalık ayracıdır
            int lastDot = cleaned.LastIndexOf('.');
            int lastComma = cleaned.LastIndexOf(',');
            if (lastDot >= 0 && lastComma >= 0)
            {
                if (lastComma > lastDot)
                {
                    cleaned = cleaned.Replace(".", "").Replace(",", ".");
                }
                else
                {
                    cleaned = cleaned.Replace(",", "");
                }
            }
            else if (lastComma >= 0)
            {
                cleaned = cleaned.Replace(",", ".");
            }

            double val;
            if (double.TryParse(cleaned, NumberStyles.Any, CultureInfo.InvariantCulture, out val))
                return val;
            return 0.0;
        }

        /// <summary>
        /// Doluluk oranını (LF) hem 0.90 -> %90.0 hem de 90 / %90 -> %90.0 olacak şekilde normalize eder.
        /// </summary>
        public static double ParseLoadFactorPct(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw))
                return 0.0;

            bool hadPercentSign = raw.Contains("%");
            double val = ParseFlexibleDouble(raw);
            if (val <= 0.0)
                return 0.0;

            if (!hadPercentSign && val > 0.0 && val <= 1.0)
            {
                val = val * 100.0;
            }

            if (val > 100.0 && val <= 1000.0)
            {
                // Güvenlik: olası 100+ değerleri 100 ile sınırla
                val = 100.0;
            }
            return Math.Round(val, 2);
        }

        private static string NormHeader(string h)
        {
            if (string.IsNullOrEmpty(h)) return "";
            string s = h.Trim().ToUpperInvariant()
                .Replace("İ", "I").Replace("ı", "I")
                .Replace("Ş", "S").Replace("ş", "S")
                .Replace("Ğ", "G").Replace("ğ", "G")
                .Replace("Ü", "U").Replace("ü", "U")
                .Replace("Ö", "O").Replace("ö", "O")
                .Replace("Ç", "C").Replace("ç", "C")
                .Replace("_", " ")
                .Replace("-", " ")
                .Replace(".", " ");
            return Regex.Replace(s, @"\s+", " ").Trim();
        }

        private static List<KeyValuePair<int, List<string>>> ReadAnyTabularRows(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
                throw new FileNotFoundException("Dosya bulunamadı: " + filePath);

            string ext = (Path.GetExtension(filePath) ?? "").ToLowerInvariant();
            if (ext == ".xlsx")
            {
                try
                {
                    return ReadAllXlsxSheetsRows(filePath);
                }
                catch
                {
                    try
                    {
                        return SpreadsheetReader.ReadXlsxRows(filePath);
                    }
                    catch
                    {
                        return SpreadsheetReader.ReadCsvRows(filePath);
                    }
                }
            }
            return SpreadsheetReader.ReadCsvRows(filePath);
        }

        /// <summary>
        /// Bir .xlsx çalışma kitabındaki TÜM çalışma sayfalarını (sheet1.xml, sheet2.xml vb.) okur.
        /// Böylece PivotTable raporu veya grup tablosu hangi sekmede olursa olsun eksiksiz okunur.
        /// </summary>
        private static List<KeyValuePair<int, List<string>>> ReadAllXlsxSheetsRows(string filePath)
        {
            List<KeyValuePair<int, List<string>>> allRows = new List<KeyValuePair<int, List<string>>>();
            XmlReaderSettings xrs = new XmlReaderSettings
            {
                IgnoreComments = true,
                IgnoreWhitespace = true,
                DtdProcessing = DtdProcessing.Ignore
            };

            using (FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 65536))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read))
            {
                List<string> sharedStrings = new List<string>(4096);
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
                    using (XmlReader xr = XmlReader.Create(s, xrs))
                    {
                        StringBuilder siText = new StringBuilder();
                        while (xr.Read())
                        {
                            if (xr.NodeType == XmlNodeType.Element && xr.LocalName == "si")
                            {
                                if (xr.IsEmptyElement)
                                {
                                    sharedStrings.Add("");
                                    continue;
                                }
                                siText.Clear();
                                int siDepth = xr.Depth;
                                bool inT = false;
                                while (xr.Read())
                                {
                                    if (xr.NodeType == XmlNodeType.EndElement)
                                    {
                                        if (xr.Depth == siDepth && xr.LocalName == "si")
                                            break;
                                        if (xr.LocalName == "t")
                                            inT = false;
                                    }
                                    else if (xr.NodeType == XmlNodeType.Element && xr.LocalName == "t" && !xr.IsEmptyElement)
                                    {
                                        inT = true;
                                    }
                                    else if (inT && (xr.NodeType == XmlNodeType.Text || xr.NodeType == XmlNodeType.Whitespace || xr.NodeType == XmlNodeType.SignificantWhitespace || xr.NodeType == XmlNodeType.CDATA))
                                    {
                                        siText.Append(xr.Value);
                                    }
                                }
                                sharedStrings.Add(siText.ToString());
                            }
                        }
                    }
                }

                List<ZipArchiveEntry> sheetEntries = zip.Entries
                    .Where(e => e.FullName.StartsWith("xl/worksheets/sheet", StringComparison.OrdinalIgnoreCase) &&
                                e.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                    .OrderBy(e => e.FullName, StringComparer.OrdinalIgnoreCase)
                    .ToList();

                if (sheetEntries.Count == 0)
                    return SpreadsheetReader.ReadXlsxRows(filePath);

                int globalRowCounter = 0;
                foreach (ZipArchiveEntry sheetEntry in sheetEntries)
                {
                    using (Stream s = sheetEntry.Open())
                    using (XmlReader xr = XmlReader.Create(s, xrs))
                    {
                        while (xr.Read())
                        {
                            if (xr.NodeType == XmlNodeType.Element && xr.LocalName == "row")
                            {
                                globalRowCounter++;
                                List<string> rowCells = new List<string>();
                                if (!xr.IsEmptyElement)
                                {
                                    int rowDepth = xr.Depth;
                                    int nextColIdx = 0;
                                    while (xr.Read())
                                    {
                                        if (xr.NodeType == XmlNodeType.EndElement && xr.Depth == rowDepth && xr.LocalName == "row")
                                            break;

                                        if (xr.NodeType == XmlNodeType.Element && xr.LocalName == "c")
                                        {
                                            string cellRef = xr.GetAttribute("r") ?? "";
                                            string cellType = xr.GetAttribute("t") ?? "";
                                            int colIdx = !string.IsNullOrEmpty(cellRef) ? XlsxColRefToIndex(cellRef) : nextColIdx;
                                            nextColIdx = colIdx + 1;

                                            string val = "";
                                            if (!xr.IsEmptyElement)
                                            {
                                                int cDepth = xr.Depth;
                                                bool inVal = false;
                                                while (xr.Read())
                                                {
                                                    if (xr.NodeType == XmlNodeType.EndElement)
                                                    {
                                                        if (xr.Depth == cDepth && xr.LocalName == "c")
                                                            break;
                                                        if (xr.LocalName == "v" || xr.LocalName == "t")
                                                            inVal = false;
                                                    }
                                                    else if (xr.NodeType == XmlNodeType.Element && (xr.LocalName == "v" || xr.LocalName == "t") && !xr.IsEmptyElement)
                                                    {
                                                        inVal = true;
                                                    }
                                                    else if (inVal && (xr.NodeType == XmlNodeType.Text || xr.NodeType == XmlNodeType.Whitespace || xr.NodeType == XmlNodeType.SignificantWhitespace || xr.NodeType == XmlNodeType.CDATA))
                                                    {
                                                        val += xr.Value;
                                                    }
                                                }
                                                if (cellType == "s" && !string.IsNullOrEmpty(val))
                                                {
                                                    int ssIdx;
                                                    if (int.TryParse(val, NumberStyles.Integer, CultureInfo.InvariantCulture, out ssIdx) &&
                                                        ssIdx >= 0 && ssIdx < sharedStrings.Count)
                                                    {
                                                        val = sharedStrings[ssIdx];
                                                    }
                                                }
                                            }

                                            while (rowCells.Count <= colIdx)
                                                rowCells.Add("");
                                            rowCells[colIdx] = (val ?? "").Trim();
                                        }
                                    }
                                }
                                allRows.Add(new KeyValuePair<int, List<string>>(globalRowCounter, rowCells));
                            }
                        }
                    }
                }
            }
            return allRows;
        }

        private static int XlsxColRefToIndex(string cellRef)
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

        private static string GetCell(List<string> cells, int idx)
        {
            if (cells == null || idx < 0 || idx >= cells.Count)
                return "";
            return (cells[idx] ?? "").Trim();
        }

        private static bool IsPivotTotalOrSummaryToken(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw))
                return false;
            string u = NormHeader(raw);
            return u.Contains("TOTAL") || u.Contains("TOPLAM") || u.Contains("GENEL") || u.Contains("SUBTOTAL") || u == "(BLANK)";
        }

        /// <summary>
        /// Sınıf / Fare Basis hücresinden (örn. "6MSTE390" -> 390, "GG155" -> 155) veya doğrudan sayısal
        /// "Base+YR" hücresinden (örn. "390", "155 USD") birim grup ücretini çıkarır.
        /// </summary>
        public static bool TryExtractFareFromClassOrText(string raw, out double fare, out string currency)
        {
            fare = 0.0;
            currency = "";
            if (string.IsNullOrWhiteSpace(raw))
                return false;

            string s = raw.Trim().ToUpperInvariant();
            if (s.Contains("EUR") || s.Contains("€")) currency = "EUR";
            else if (s.Contains("TRY") || s.Contains("TL") || s.Contains("₺")) currency = "TRY";
            else if (s.Contains("USD") || s.Contains("$")) currency = "USD";

            // 1. Örn: "6MSTE390", "6MSAW220", "GG155" gibi harf + sonunda 2-4 haneli ücret kodu olan Fare Basis
            Match mBasis = Regex.Match(s, @"^[A-Z0-9]*[A-Z](\d{2,4})$");
            if (mBasis.Success)
            {
                double v;
                if (double.TryParse(mBasis.Groups[1].Value, NumberStyles.Any, CultureInfo.InvariantCulture, out v) && v >= 15 && v <= 5000)
                {
                    fare = v;
                    return true;
                }
            }

            // 2. Doğrudan sayısal ücret (örn: "390", "155,50", "160 USD")
            if (!Regex.IsMatch(s, @"[A-Z]{4,}"))
            {
                double directVal = ParseFlexibleDouble(s);
                if (directVal >= 10.0 && directVal <= 15000.0)
                {
                    fare = directVal;
                    return true;
                }
            }

            return false;
        }

        private static string StripPivotHeaderAffixes(string normHeader)
        {
            if (string.IsNullOrWhiteSpace(normHeader))
                return "";

            string s = normHeader.Trim();
            // OLAP köşeli parantez hiyerarşisi varsa son parçayı al: örn. "[MEASURES] [CAP]" veya "[DIM] [MARKET SEMIROUTE]"
            if (s.Contains("[") && s.Contains("]"))
            {
                MatchCollection matches = Regex.Matches(s, @"\[([^\[\]]+)\]");
                if (matches.Count > 0)
                {
                    string lastToken = matches[matches.Count - 1].Groups[1].Value.Trim();
                    if (!string.IsNullOrWhiteSpace(lastToken) && lastToken != "MEASURES")
                        s = lastToken;
                }
            }

            string[] prefixes = new string[]
            {
                "SUM OF ", "AVERAGE OF ", "AVG OF ", "COUNT OF ", "MAX OF ", "MIN OF ", "VALUES OF ",
                "TOPLAM ", "ORTALAMA ", "SAYISI ", "ADET ", "DEGER ", "TOTAL "
            };
            bool changed = true;
            while (changed)
            {
                changed = false;
                for (int i = 0; i < prefixes.Length; i++)
                {
                    if (s.StartsWith(prefixes[i], StringComparison.OrdinalIgnoreCase) && s.Length > prefixes[i].Length)
                    {
                        s = s.Substring(prefixes[i].Length).Trim();
                        changed = true;
                        break;
                    }
                }
            }

            string[] suffixes = new string[]
            {
                " TOPLAMI", " ORTALAMASI", " SAYISI", " ADEDI", " SUM", " AVG", " AVERAGE"
            };
            for (int i = 0; i < suffixes.Length; i++)
            {
                if (s.EndsWith(suffixes[i], StringComparison.OrdinalIgnoreCase) && s.Length > suffixes[i].Length)
                {
                    s = s.Substring(0, s.Length - suffixes[i].Length).Trim();
                    break;
                }
            }

            return s;
        }

        // =====================================================================
        // 2. ŞİRKET UÇUŞ RAPORU PARSER (PIVOT TABLE & DÜZ TABLO: MARKET_SEMIROUTE, FLIGHT_YM, FLIGHT_YMD, LF, UNIT_REV, LF_L, UNIT_REV_L, PAX, CAP, CYCLE...)
        // =====================================================================
        public static List<CompanyFlightMetricRow> ParseCompanyFlightReport(string filePath, string datasetTag, int defaultCapacity)
        {
            List<KeyValuePair<int, List<string>>> rows = ReadAnyTabularRows(filePath);
            return ParseCompanyFlightRows(rows, datasetTag, defaultCapacity);
        }

        public static List<CompanyFlightMetricRow> ParseCompanyFlightRows(List<KeyValuePair<int, List<string>>> rows, string datasetTag, int defaultCapacity)
        {
            List<CompanyFlightMetricRow> result = new List<CompanyFlightMetricRow>();
            if (rows == null || rows.Count == 0)
                return result;

            int capDefault = defaultCapacity > 0 ? defaultCapacity : DefaultAircraftSeats;
            int headerIdx = -1;
            int colRoute = -1, colOrig = -1, colDest = -1;
            int colYm = -1, colYmd = -1;
            int colLf = -1, colUnitRev = -1;
            int colLfL = -1, colUnitRevL = -1;
            int colPax = -1, colPaxL = -1;
            int colCap = -1, colCapL = -1;
            int colCycle = -1, colCycleL = -1;
            int colRask = -1, colRaskL = -1;
            int colNetYrRev = -1, colKbGelir = -1;
            int colFlightNo = -1, colCurrency = -1, colDataset = -1;

            // PivotTable raporlarında üstte 30-60 satır filtre/slicer alanı olabildiği için tüm satırları (en fazla ilk 500 satırı) tara
            int maxHeaderScan = Math.Min(rows.Count, 500);
            for (int r = 0; r < maxHeaderScan; r++)
            {
                List<string> cells = rows[r].Value;
                if (cells == null || cells.Count == 0) continue;

                int cRoute = -1, cOrig = -1, cDest = -1, cYm = -1, cYmd = -1;
                int cLf = -1, cRev = -1, cLfL = -1, cRevL = -1;
                int cPax = -1, cPaxL = -1, cCap = -1, cCapL = -1;
                int cCyc = -1, cCycL = -1, cRask = -1, cRaskL = -1;
                int cNetYr = -1, cKb = -1, cFlt = -1, cCur = -1, cDs = -1;

                for (int c = 0; c < cells.Count; c++)
                {
                    string rawCell = (cells[c] ?? "").Trim();
                    if (string.IsNullOrEmpty(rawCell)) continue;
                    string nh = StripPivotHeaderAffixes(NormHeader(rawCell));
                    if (string.IsNullOrEmpty(nh)) continue;
                    string nhNoSpace = nh.Replace(" ", "");
                    bool hasPct = rawCell.Contains("%");

                    if (cRoute < 0 && (nhNoSpace.Contains("MARKETSEMIROUTE") || nhNoSpace.Contains("SEMIROUTE") ||
                        nh == "MARKET ROUTE" || nh == "ROUTE" || nh == "PARKUR" || nh == "ROTA" || nh == "HAT" || nh == "SECTOR" || nh == "OD"))
                    {
                        cRoute = c;
                    }
                    else if (cOrig < 0 && (nh == "FROM" || nh == "ORIG" || nh == "ORIGIN" || nh == "DEP" || nh == "KALKIS" || nh == "FROM AIRPORT"))
                    {
                        cOrig = c;
                    }
                    else if (cDest < 0 && (nh == "TO" || nh == "DEST" || nh == "DESTINATION" || nh == "ARR" || nh == "VARIS" || nh == "TO AIRPORT"))
                    {
                        cDest = c;
                    }
                    else if (cYm < 0 && (nhNoSpace == "FLIGHTYM" || nhNoSpace == "FLTYM" || nh == "YM" || nh == "YEAR MONTH" || nh == "YIL AY" || nh == "AY"))
                    {
                        cYm = c;
                    }
                    else if (cYmd < 0 && (nhNoSpace == "FLIGHTYMD" || nhNoSpace == "FLTYMD" || nh == "YMD" ||
                             nhNoSpace == "FLIGHTDATE" || nhNoSpace == "FLTDATE" || nhNoSpace == "SCHDEPDT" ||
                             nh == "TARIH" || nh == "UCUS TARIHI" || nh == "DATE"))
                    {
                        cYmd = c;
                    }
                    else if (cLfL < 0 && (nh == "LF L" || nhNoSpace == "LFL" || nhNoSpace == "LFLASTYEAR" || nhNoSpace == "LFLY"))
                    {
                        cLfL = c;
                    }
                    else if (cLf < 0 && !nh.EndsWith(" DIFF") && !nh.EndsWith(" L") &&
                             (nh == "LF" || nh == "LF%" || nh == "DF" || nh == "DF%" || nhNoSpace == "LF%" || nhNoSpace == "DF%" ||
                              nhNoSpace == "LOADFACTOR" || nhNoSpace == "LFPCT" || nhNoSpace == "DFPCT" || nh == "DOLULUK" || nh == "DOLULUK%" || nh == "DOLULUK ORANI"))
                    {
                        cLf = c;
                    }
                    else if (cRevL < 0 && !hasPct && (nh == "UNIT REV L" || nhNoSpace == "UNITREVL" || nhNoSpace == "UNITREVLY"))
                    {
                        cRevL = c;
                    }
                    else if (cRev < 0 && !hasPct && !nh.EndsWith(" DIFF") && !nh.EndsWith(" L") &&
                             (nhNoSpace == "UNITREV" || nhNoSpace == "UNITREVENUE" ||
                              nh == "BIRIM GELIR" || nh == "ORTALAMA UCRET" || nh == "YIELD" || nh == "AVG FARE" || nh == "UCRET"))
                    {
                        cRev = c;
                    }
                    else if (cPaxL < 0 && !hasPct && (nh == "PAX L" || nhNoSpace == "PAXL" || nh == "SEAT SOLD L" || nhNoSpace == "SEATSOLDL"))
                    {
                        cPaxL = c;
                    }
                    else if (cPax < 0 && !hasPct && !nh.EndsWith(" L") && !nh.EndsWith(" DIFF") &&
                             (nh == "PAX" || nhNoSpace == "PAXCOUNT" || nh == "YOLCU" || nh == "YOLCU SAYISI" || nh == "SEAT SOLD" || nhNoSpace == "SEATSOLD"))
                    {
                        cPax = c;
                    }
                    else if (cCapL < 0 && !hasPct && (nh == "CAP L" || nhNoSpace == "CAPL" || nh == "CAPACITY L" || nh == "KAPASITE L" || nh == "KOLTUK L"))
                    {
                        cCapL = c;
                    }
                    else if (cCap < 0 && !hasPct && !nh.EndsWith(" L") && !nh.EndsWith(" DIFF") &&
                             (nh == "CAP" || nh == "CAPACITY" || nh == "KAPASITE" || nh == "KOLTUK" ||
                              nh.Contains("KAPASITE") || nh == "ARZ KOLTUK" || nh == "KOLTUK SAYISI" || nh == "SEATS"))
                    {
                        cCap = c;
                    }
                    else if (cCycL < 0 && !hasPct && (nh == "CYCLE L" || nhNoSpace == "CYCLEL" || nh == "KONMA L" || nhNoSpace == "KONMAL"))
                    {
                        cCycL = c;
                    }
                    else if (cCyc < 0 && !hasPct && !nh.EndsWith(" L") && !nh.EndsWith(" DIFF") &&
                             (nh == "CYCLE" || nh == "KONMA" || nh.Contains("KONMA") || nh == "FREKANS" || nh == "SEFER SAYISI" || nh == "UCUS SAYISI"))
                    {
                        cCyc = c;
                    }
                    else if (cRaskL < 0 && !hasPct && (nh == "RASK L" || nhNoSpace == "RASKL"))
                    {
                        cRaskL = c;
                    }
                    else if (cRask < 0 && !hasPct && !nh.EndsWith(" L") && nh == "RASK")
                    {
                        cRask = c;
                    }
                    else if (cNetYr < 0 && !hasPct && !nh.EndsWith(" L") && !nh.EndsWith(" DIFF") && (nh == "NET YR REV" || nhNoSpace == "NETYRREV"))
                    {
                        cNetYr = c;
                    }
                    else if (cKb < 0 && !hasPct && !nh.EndsWith(" L") && (nh == "KB GELIR" || nhNoSpace == "KBGELIR"))
                    {
                        cKb = c;
                    }
                    else if (cFlt < 0 && (nh.Contains("FLIGHT NO") || nh.Contains("FLT NO") || nh == "SEFER NO"))
                    {
                        cFlt = c;
                    }
                    else if (cCur < 0 && (nh == "CURRENCY" || nh == "CURR" || nh == "DOVIZ" || nh == "PARA BIRIMI"))
                    {
                        cCur = c;
                    }
                    else if (cDs < 0 && nh == "DATASET")
                    {
                        cDs = c;
                    }
                }

                if ((cRoute >= 0 || (cOrig >= 0 && cDest >= 0)) && (cLf >= 0 || cRev >= 0 || cYmd >= 0 || cYm >= 0))
                {
                    headerIdx = r;
                    colRoute = cRoute;
                    colOrig = cOrig;
                    colDest = cDest;
                    colYm = cYm;
                    colYmd = cYmd;
                    colLf = cLf;
                    colUnitRev = cRev;
                    colLfL = cLfL;
                    colUnitRevL = cRevL;
                    colPax = cPax;
                    colPaxL = cPaxL;
                    colCap = cCap;
                    colCapL = cCapL;
                    colCycle = cCyc;
                    colCycleL = cCycL;
                    colRask = cRask;
                    colRaskL = cRaskL;
                    colNetYrRev = cNetYr;
                    colKbGelir = cKb;
                    colFlightNo = cFlt;
                    colCurrency = cCur;
                    colDataset = cDs;
                    break;
                }
            }

            int startRow = headerIdx >= 0 ? headerIdx + 1 : 0;
            if (headerIdx < 0)
            {
                // Başlıksız standart 5 sütun düzeni: MARKET_SEMIROUTE | FLIGHT_YM | FLIGHT_YMD | LF | UNIT_REV
                colRoute = 0;
                colYm = 1;
                colYmd = 2;
                colLf = 3;
                colUnitRev = 4;
            }

            // PivotTable'da gruplanmış satırlarda üstteki MARKET_SEMIROUTE (örn. CDGESB) ve FLIGHT_YM (örn. 202501)
            // alt satırlarda boş bırakılabildiği için son geçerli değerleri aşağıya taşı (carry-forward)
            string carryRoute = "";
            string carryYm = "";

            for (int r = startRow; r < rows.Count; r++)
            {
                List<string> cells = rows[r].Value;
                if (cells == null || cells.Count == 0) continue;

                string rawRoute = colRoute >= 0 ? GetCell(cells, colRoute) : "";
                if (string.IsNullOrWhiteSpace(rawRoute) && colOrig >= 0 && colDest >= 0)
                {
                    string o = GetCell(cells, colOrig);
                    string d = GetCell(cells, colDest);
                    if (!string.IsNullOrWhiteSpace(o) && !string.IsNullOrWhiteSpace(d))
                        rawRoute = o + "-" + d;
                }

                string rawYmd = colYmd >= 0 ? GetCell(cells, colYmd) : "";
                string rawYm = colYm >= 0 ? GetCell(cells, colYm) : "";

                // Eğer başka bir sayfanın başlık satırına denk geldiysek atla
                if (!string.IsNullOrWhiteSpace(rawRoute))
                {
                    string nhRouteCheck = NormHeader(rawRoute).Replace(" ", "");
                    if (nhRouteCheck.Contains("MARKETSEMIROUTE") || nhRouteCheck == "PARKUR" || nhRouteCheck == "ROTA")
                    {
                        carryRoute = "";
                        carryYm = "";
                        continue;
                    }
                }

                // PivotTable ara toplam / genel toplam ("CDGESB Total", "202501 Total", "Grand Total", "Genel Toplam")
                // veya tüm boyut hücreleri boş bırakılmış en alt genel toplam satırlarını atla
                if ((string.IsNullOrWhiteSpace(rawRoute) && string.IsNullOrWhiteSpace(rawYm) && string.IsNullOrWhiteSpace(rawYmd)) ||
                    IsPivotTotalOrSummaryToken(rawRoute) || IsPivotTotalOrSummaryToken(rawYm) || IsPivotTotalOrSummaryToken(rawYmd))
                {
                    continue;
                }

                if (!string.IsNullOrWhiteSpace(rawRoute))
                {
                    string candRoute = NormalizeMarketSemiRoute(rawRoute);
                    if (Regex.IsMatch(candRoute, @"^[A-Z]{3}-[A-Z]{3}$"))
                    {
                        carryRoute = candRoute;
                        // Yeni parkura geçildiğinde eğer bu satırda yeni YM yoksa eski YM'yi sıfırla
                        if (!string.IsNullOrWhiteSpace(rawYm))
                            carryYm = rawYm;
                    }
                    else
                    {
                        continue;
                    }
                }

                if (!string.IsNullOrWhiteSpace(rawYm))
                {
                    carryYm = rawYm;
                }

                string normRoute = !string.IsNullOrWhiteSpace(rawRoute)
                    ? NormalizeMarketSemiRoute(rawRoute)
                    : carryRoute;

                if (string.IsNullOrWhiteSpace(normRoute) || !Regex.IsMatch(normRoute, @"^[A-Z]{3}-[A-Z]{3}$"))
                    continue;

                string effectiveYmRaw = !string.IsNullOrWhiteSpace(rawYm) ? rawYm : carryYm;

                string orig, dest;
                SplitSemiRoute(normRoute, out orig, out dest);

                DateTime parsedDt;
                DateTime? dtNullable = null;
                if (TryParseFlexibleDate(rawYmd, out parsedDt))
                {
                    dtNullable = parsedDt;
                }
                else if (string.IsNullOrWhiteSpace(effectiveYmRaw) && !string.IsNullOrWhiteSpace(rawYmd))
                {
                    // Eğer YMD sütununa 202505 gibi YM yazılmışsa
                    effectiveYmRaw = rawYmd;
                }

                int ymYear, ymMonth;
                string normYm = NormalizeFlightYm(effectiveYmRaw, dtNullable, out ymYear, out ymMonth);
                if (!dtNullable.HasValue && ymYear <= 0 && ymMonth <= 0)
                    continue;

                double lfPct = colLf >= 0 ? ParseLoadFactorPct(GetCell(cells, colLf)) : 0.0;
                double unitRev = colUnitRev >= 0 ? ParseFlexibleDouble(GetCell(cells, colUnitRev)) : 0.0;
                double lfLPct = colLfL >= 0 ? ParseLoadFactorPct(GetCell(cells, colLfL)) : 0.0;
                double unitRevL = colUnitRevL >= 0 ? ParseFlexibleDouble(GetCell(cells, colUnitRevL)) : 0.0;

                if (lfPct <= 0.0 && unitRev <= 0.0 && lfLPct <= 0.0 && unitRevL <= 0.0)
                    continue;

                double rawCycle = 1.0;
                int cycleVal = 1;
                if (colCycle >= 0)
                {
                    double parsedCycDbl = ParseFlexibleDouble(GetCell(cells, colCycle));
                    if (parsedCycDbl >= 0.5 && parsedCycDbl <= 5000.0)
                    {
                        rawCycle = parsedCycDbl;
                        cycleVal = Math.Max(1, (int)Math.Round(parsedCycDbl, MidpointRounding.AwayFromZero));
                    }
                }

                double rawCycleL = 1.0;
                int cycleLVal = 1;
                if (colCycleL >= 0)
                {
                    double parsedCycLDbl = ParseFlexibleDouble(GetCell(cells, colCycleL));
                    if (parsedCycLDbl >= 0.5 && parsedCycLDbl <= 5000.0)
                    {
                        rawCycleL = parsedCycLDbl;
                        cycleLVal = Math.Max(1, (int)Math.Round(parsedCycLDbl, MidpointRounding.AwayFromZero));
                    }
                }

                double rawPax = colPax >= 0 ? ParseFlexibleDouble(GetCell(cells, colPax)) : 0.0;
                int soldPaxVal = 0;
                if (rawPax > 0)
                {
                    soldPaxVal = rawCycle > 1.0
                        ? (int)Math.Round(rawPax / rawCycle, MidpointRounding.AwayFromZero)
                        : (int)Math.Round(rawPax, MidpointRounding.AwayFromZero);
                }

                double rawPaxL = colPaxL >= 0 ? ParseFlexibleDouble(GetCell(cells, colPaxL)) : 0.0;
                int paxLVal = 0;
                if (rawPaxL > 0)
                {
                    paxLVal = rawCycleL > 1.0
                        ? (int)Math.Round(rawPaxL / rawCycleL, MidpointRounding.AwayFromZero)
                        : (int)Math.Round(rawPaxL, MidpointRounding.AwayFromZero);
                }

                // Geçmiş veride CAP / CYCLE, İleri tarih verisinde Kapasite / Konma ile gerçek uçak kapasitesini bul
                double rawCap = colCap >= 0 ? ParseFlexibleDouble(GetCell(cells, colCap)) : 0.0;
                int rowCap = capDefault;
                bool hasExplicitCap = false;
                if (rawCap > 0)
                {
                    double perFlightCapDbl = rawCap / rawCycle;
                    if (perFlightCapDbl >= 25.0 && perFlightCapDbl <= 550.0)
                    {
                        rowCap = (int)Math.Round(perFlightCapDbl, MidpointRounding.AwayFromZero);
                        hasExplicitCap = true;
                    }
                    else if (rawCap >= 25.0 && rawCap <= 550.0)
                    {
                        // Eğer kaynak tabloda CAP zaten tek seferlik kapasite olarak yazılmışsa (örn. CAP=189, CYCLE=30)
                        rowCap = (int)Math.Round(rawCap, MidpointRounding.AwayFromZero);
                        rawCap = rowCap * rawCycle;
                        hasExplicitCap = true;
                    }
                }
                else if (soldPaxVal > 0 && lfPct >= 10.0 && lfPct <= 100.0)
                {
                    double inferredCap = soldPaxVal / (lfPct / 100.0);
                    if (inferredCap >= 40.0 && inferredCap <= 450.0)
                    {
                        rowCap = (int)Math.Round(inferredCap, MidpointRounding.AwayFromZero);
                        rawCap = rowCap * rawCycle;
                    }
                }

                // Eğer LF sütunu boş/0 gelmiş ancak PAX ve CAP doluysa LF yüzdesini gerçek kapasiteden hesapla
                if (lfPct <= 0.0 && soldPaxVal > 0 && rowCap > 0)
                {
                    lfPct = Math.Min(100.0, Math.Round((soldPaxVal * 100.0) / rowCap, 2));
                }

                double rawCapL = colCapL >= 0 ? ParseFlexibleDouble(GetCell(cells, colCapL)) : 0.0;
                int capLVal = 0;
                if (rawCapL > 0)
                {
                    double perFlightCapLDbl = rawCapL / rawCycleL;
                    if (perFlightCapLDbl >= 25.0 && perFlightCapLDbl <= 550.0)
                    {
                        capLVal = (int)Math.Round(perFlightCapLDbl, MidpointRounding.AwayFromZero);
                    }
                    else if (rawCapL >= 25.0 && rawCapL <= 550.0)
                    {
                        capLVal = (int)Math.Round(rawCapL, MidpointRounding.AwayFromZero);
                        rawCapL = capLVal * rawCycleL;
                    }
                }

                if (!hasExplicitCap && capLVal >= 25)
                {
                    rowCap = capLVal;
                    rawCap = rawCapL;
                    rawCycle = rawCycleL;
                    cycleVal = cycleLVal;
                    hasExplicitCap = true;
                }

                double raskVal = colRask >= 0 ? ParseFlexibleDouble(GetCell(cells, colRask)) : 0.0;
                double raskLVal = colRaskL >= 0 ? ParseFlexibleDouble(GetCell(cells, colRaskL)) : 0.0;
                double netYrVal = colNetYrRev >= 0 ? ParseFlexibleDouble(GetCell(cells, colNetYrRev)) : 0.0;
                double kbVal = colKbGelir >= 0 ? ParseFlexibleDouble(GetCell(cells, colKbGelir)) : 0.0;

                string cur = colCurrency >= 0 ? GetCell(cells, colCurrency).ToUpperInvariant() : "USD";
                if (string.IsNullOrWhiteSpace(cur)) cur = "USD";

                string dsTag = colDataset >= 0 ? GetCell(cells, colDataset) : "";
                if (string.IsNullOrWhiteSpace(dsTag))
                    dsTag = string.IsNullOrWhiteSpace(datasetTag) ? "PAST" : datasetTag;

                CompanyFlightMetricRow metricRow = new CompanyFlightMetricRow
                {
                    MarketSemiRoute = normRoute,
                    Origin = orig,
                    Destination = dest,
                    FlightYm = normYm,
                    FlightYmd = dtNullable.HasValue ? dtNullable.Value.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : "",
                    ParsedDate = dtNullable,
                    Year = dtNullable.HasValue ? dtNullable.Value.Year : ymYear,
                    Month = dtNullable.HasValue ? dtNullable.Value.Month : ymMonth,
                    Day = dtNullable.HasValue ? dtNullable.Value.Day : 0,
                    LoadFactorPct = lfPct,
                    UnitRev = Math.Round(unitRev, 2),
                    LfLastYearPct = lfLPct,
                    UnitRevLastYear = Math.Round(unitRevL, 2),
                    SoldPax = soldPaxVal,
                    PaxLastYear = paxLVal,
                    CycleCount = cycleVal,
                    CycleLastYear = cycleLVal,
                    RawTotalCap = rawCap > 0 ? rawCap : (rowCap * rawCycle),
                    RawCycleCount = rawCycle,
                    RawCapLastYear = rawCapL > 0 ? rawCapL : (capLVal * rawCycleL),
                    HasExplicitCapacity = hasExplicitCap,
                    CapLastYear = capLVal,
                    Rask = Math.Round(raskVal, 2),
                    RaskLastYear = Math.Round(raskLVal, 2),
                    NetYrRev = Math.Round(netYrVal, 2),
                    KbGelir = Math.Round(kbVal, 2),
                    Currency = cur,
                    FlightNo = colFlightNo >= 0 ? GetCell(cells, colFlightNo) : "",
                    Capacity = rowCap,
                    SourceDataset = dsTag
                };
                result.Add(metricRow);
            }

            if (colYmd >= 0 && colYm >= 0 && result.Count > 1 && result.Any(x => x.ParsedDate.HasValue) && result.Any(x => !x.ParsedDate.HasValue))
            {
                result = result.Where(x => x.ParsedDate.HasValue).ToList();
            }

            return result;
        }

        // =====================================================================
        // 3. ACENTE GRUP TALEP EXCEL'İ VE PANODAN YAPIŞTIRMA PARSER
        // (Hem 4 Segmentli 'AJET GRUP TALEP LİSTESİ' Tablosunu Hem Standart Listeleri Okur)
        // =====================================================================
    }
}
