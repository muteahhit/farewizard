using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace FareWizard
{
    /// <summary>
    /// Hicri Takvim kaynaklı her yıl ~11 gün kayan Dini Bayram (Ramazan Bayramı / Kurban Bayramı) dönem tanımı.
    /// Geçmiş yıl karşılaştırmalarında aynı miladi takvim günü yerine bayram-bayram eşleştirmesi yapmak
    /// ve acentenin bayram talebini otomatik algılamak için kullanılır.
    /// </summary>
    public class ReligiousHolidayPeriod
    {
        public string HolidayCode { get; set; } // "RAMAZAN" veya "KURBAN"
        public int Year { get; set; }
        public DateTime ArifeDate { get; set; }
        public DateTime StartDate { get; set; }
        public DateTime EndDate { get; set; }
        public DateTime WaveStart { get; set; }
        public DateTime WaveEnd { get; set; }
        public string DisplayName { get; set; }

        public string FormattedOfficialRange
        {
            get
            {
                return string.Format(CultureInfo.InvariantCulture, "{0:dd/MM/yyyy} - {1:dd/MM/yyyy}", StartDate, EndDate);
            }
        }

        public string FormattedWaveRange
        {
            get
            {
                return string.Format(CultureInfo.InvariantCulture, "{0:dd/MM/yyyy} - {1:dd/MM/yyyy}", WaveStart, WaveEnd);
            }
        }
    }

    /// <summary>
    /// Hat bazlı Peak (Tatil / Bayram / Özel Dönem) tarih kuralı.
    /// Örn: RouteOrAirport = "BUD" veya "SAW-BUD", 25/03/2027 - 04/04/2027, "2027 Budapeşte Paskalya Peak", +%15
    /// </summary>
    public class RoutePeakDateRule
    {
        public string Id { get; set; }
        public string RouteOrAirport { get; set; }
        public DateTime StartDate { get; set; }
        public DateTime EndDate { get; set; }
        public string PeakName { get; set; }
        public double PremiumPct { get; set; }

        public RoutePeakDateRule()
        {
            Id = Guid.NewGuid().ToString("N").Substring(0, 8);
            RouteOrAirport = "";
            StartDate = DateTime.Today;
            EndDate = DateTime.Today;
            PeakName = "Peak Dönem";
            PremiumPct = 15.0;
        }

        public string FormattedDateRange
        {
            get
            {
                if (StartDate.Date == EndDate.Date)
                    return StartDate.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
                return string.Format(CultureInfo.InvariantCulture, "{0:dd/MM/yyyy} - {1:dd/MM/yyyy}", StartDate, EndDate);
            }
        }
    }

    /// <summary>
    /// Havalimanı veya Parkur bazlı USD vergi kaydı.
    /// Havuzdan alınan toplam ücretlerden verginin düşülerek Net (Base+YR) bulunması için kullanılır.
    /// </summary>
    public class RouteTaxUsdEntry
    {
        public string RouteOrAirportCode { get; set; }
        public double TaxUsd { get; set; }
        public string Description { get; set; }

        public RouteTaxUsdEntry()
        {
            RouteOrAirportCode = "";
            TaxUsd = 0.0;
            Description = "";
        }
    }

    /// <summary>
    /// Parkur Mil (AirmilesCalculator.com standardı), Mil Bazlı Prorasyon (Yurtdışı-Yurtdışı bağlantılı talepler),
    /// Hat Özelinde Peak Tarih Yönetimi, Vergi (USD) Ayrıştırma ve Sınıf Bazlı ("6"=Seri, "G"=Hac/Umre, Diğer=Münferit)
    /// Sınıflandırma Yöneticisi.
    /// </summary>
    public static class RouteMileageAndTaxManager
    {
        private static readonly object _syncLock = new object();

        // Türkiye havalimanları + ECN (ADA Adana Şakirpaşa kapatıldığı için aktif listeden çıkarıldı, yerine COV Çukurova kullanılır)
        private static readonly HashSet<string> _turkishAirports = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "SAW", "IST", "ISL", "ESB", "AYT", "ADB", "COV", "TZX", "DLM", "BJV",
            "GZT", "ASR", "DIY", "ERZ", "VAN", "SZF", "ONQ", "EDO", "DNZ", "MLX",
            "EZS", "HTY", "MZH", "KYA", "NAV", "VAS", "GZP", "MQM", "BAL", "IGD",
            "KSY", "AJI", "RZV", "BGG", "SXZ", "NKT", "TJK", "KFS", "AOE", "KZR",
            "USQ", "CKZ", "TEQ", "ISE", "NOP", "MSR", "ERC", "GNY", "YKO", "KCM",
            "ADF", "OGU", "ECN"
        };

        // Havalimanı WGS84 Enlem/Boylam Koordinatları (Türkiye + 5-6 Saat Menzildeki Tüm Avrupa, BDT, Ortadoğu, Kuzey Afrika, Körfez Meydanları)
        // Great-Circle (AirmilesCalculator.com) hesabı için kullanılır.
        private static readonly Dictionary<string, double[]> _airportCoords = new Dictionary<string, double[]>(StringComparer.OrdinalIgnoreCase)
        {
            // Türkiye Ana Hub ve Meydanlar (Öncelik: SAW, ESB, AYT, COV, ADB, TZX...)
            { "SAW", new[] { 40.8986, 29.3092 } }, { "ESB", new[] { 40.1281, 32.9951 } }, { "AYT", new[] { 36.8987, 30.8005 } },
            { "COV", new[] { 36.8917, 35.0694 } }, { "ADB", new[] { 38.2924, 27.1570 } }, { "TZX", new[] { 40.9951, 39.7897 } },
            { "IST", new[] { 41.2753, 28.7519 } }, { "DLM", new[] { 36.7131, 28.7925 } }, { "BJV", new[] { 37.2506, 27.6643 } },
            { "GZT", new[] { 36.9472, 37.4787 } }, { "ASR", new[] { 38.7704, 35.4954 } }, { "DIY", new[] { 37.8939, 40.2010 } },
            { "ERZ", new[] { 39.9565, 41.1702 } }, { "VAN", new[] { 38.4682, 43.3323 } }, { "SZF", new[] { 41.2545, 36.5671 } },
            { "ONQ", new[] { 41.5064, 32.0886 } }, { "EDO", new[] { 39.5546, 27.0138 } }, { "DNZ", new[] { 37.7877, 29.7013 } },
            { "MLX", new[] { 38.4353, 38.0910 } }, { "EZS", new[] { 38.6069, 39.2914 } }, { "HTY", new[] { 36.3628, 36.2822 } },
            { "MZH", new[] { 40.8294, 35.5220 } }, { "KYA", new[] { 37.9790, 32.5619 } }, { "NAV", new[] { 38.7719, 34.5345 } },
            { "VAS", new[] { 39.8138, 36.9035 } }, { "GZP", new[] { 36.2993, 32.3014 } }, { "MQM", new[] { 37.2233, 40.6317 } },
            { "BAL", new[] { 37.9290, 41.1166 } }, { "IGD", new[] { 39.9831, 43.8764 } }, { "KSY", new[] { 40.5622, 43.1150 } },
            { "AJI", new[] { 39.6545, 43.0271 } }, { "RZV", new[] { 41.1692, 40.8414 } }, { "BGG", new[] { 38.8611, 40.5925 } },
            { "SXZ", new[] { 37.9789, 41.8404 } }, { "NKT", new[] { 37.3639, 42.0597 } }, { "TJK", new[] { 40.3063, 36.3711 } },
            { "KFS", new[] { 41.3142, 33.7958 } }, { "AOE", new[] { 39.8100, 30.5194 } }, { "KZR", new[] { 39.1114, 30.1300 } },
            { "USQ", new[] { 38.6815, 29.4717 } }, { "CKZ", new[] { 40.1377, 26.4268 } }, { "TEQ", new[] { 41.1383, 27.9191 } },
            { "ISE", new[] { 37.8554, 30.3684 } }, { "NOP", new[] { 42.0158, 35.0664 } }, { "MSR", new[] { 38.7478, 41.6612 } },
            { "ERC", new[] { 39.7102, 39.5270 } }, { "GNY", new[] { 37.4456, 38.8956 } }, { "ADF", new[] { 37.7314, 38.4689 } },
            { "OGU", new[] { 40.9670, 38.0800 } }, { "YKO", new[] { 37.5500, 44.2375 } }, { "KCM", new[] { 37.5390, 36.9534 } },
            { "ECN", new[] { 35.1547, 33.4961 } },

            // Batı ve Orta Avrupa
            { "CDG", new[] { 49.0097, 2.5479 } },   { "ORY", new[] { 48.7262, 2.3652 } },   { "LYS", new[] { 45.7256, 5.0811 } },
            { "MRS", new[] { 43.4393, 5.2214 } },   { "NCE", new[] { 43.6584, 7.2159 } },   { "TLS", new[] { 43.6291, 1.3638 } },
            { "BOD", new[] { 44.8283, -0.7156 } },  { "NTE", new[] { 47.1532, -1.6107 } },  { "SXB", new[] { 48.5383, 7.6282 } },
            { "BSL", new[] { 47.5896, 7.5299 } },   { "ZRH", new[] { 47.4647, 8.5492 } },   { "GVA", new[] { 46.2381, 6.1089 } },
            { "FRA", new[] { 50.0379, 8.5622 } },   { "MUC", new[] { 48.3538, 11.7861 } },  { "BER", new[] { 52.3667, 13.5033 } },
            { "DUS", new[] { 51.2895, 6.7668 } },   { "CGN", new[] { 50.8659, 7.1427 } },   { "STR", new[] { 48.6899, 9.2220 } },
            { "HAM", new[] { 53.6304, 9.9882 } },   { "HAJ", new[] { 52.4611, 9.6850 } },   { "NUE", new[] { 49.4987, 11.0669 } },
            { "LEJ", new[] { 51.4324, 12.2416 } },  { "FMO", new[] { 52.1346, 7.6848 } },   { "DRS", new[] { 51.1328, 13.7672 } },
            { "BRE", new[] { 53.0475, 8.7867 } },   { "DTM", new[] { 51.5183, 7.6122 } },   { "PAD", new[] { 51.6141, 8.6163 } },
            { "AMS", new[] { 52.3086, 4.7639 } },   { "RTM", new[] { 51.9569, 4.4372 } },   { "EIN", new[] { 51.4501, 5.3745 } },
            { "BRU", new[] { 50.9014, 4.4844 } },   { "CRL", new[] { 50.4592, 4.4538 } },   { "LGG", new[] { 50.6374, 5.4432 } },
            { "LUX", new[] { 49.6233, 6.2044 } },   { "VIE", new[] { 48.1103, 16.5697 } },  { "SZG", new[] { 47.7933, 13.0043 } },
            { "GRZ", new[] { 46.9911, 15.4396 } },  { "LNZ", new[] { 48.2332, 14.1875 } },  { "INN", new[] { 47.2602, 11.3440 } },

            // İngiltere & İrlanda & İskandinavya
            { "STN", new[] { 51.8850, 0.2350 } },   { "LGW", new[] { 51.1481, -0.1903 } },  { "LHR", new[] { 51.4700, -0.4543 } },
            { "LTN", new[] { 51.8747, -0.3683 } },  { "LON", new[] { 51.5074, -0.1278 } },  { "MAN", new[] { 53.3537, -2.2750 } },
            { "BHX", new[] { 52.4539, -1.7480 } },  { "EDI", new[] { 55.9500, -3.3725 } },  { "GLA", new[] { 55.8719, -4.4331 } },
            { "BRS", new[] { 51.3827, -2.7191 } },  { "DUB", new[] { 53.4213, -6.2701 } },  { "CPH", new[] { 55.6180, 12.6508 } },
            { "BLL", new[] { 55.7403, 9.1518 } },   { "AAL", new[] { 57.0928, 9.8492 } },   { "ARN", new[] { 59.6519, 17.9186 } },
            { "GOT", new[] { 57.6628, 12.2798 } },  { "MMX", new[] { 55.5363, 13.3762 } },  { "OSL", new[] { 60.1939, 11.1004 } },
            { "HEL", new[] { 60.3172, 24.9633 } },

            // Güney Avrupa (İspanya, Portekiz, İtalya, Malta, Yunanistan)
            { "MAD", new[] { 40.4936, -3.5668 } },  { "BCN", new[] { 41.2971, 2.0785 } },   { "AGP", new[] { 36.6749, -4.4991 } },
            { "VLC", new[] { 39.4893, -0.4816 } },  { "BIO", new[] { 43.3011, -2.9106 } },  { "SVQ", new[] { 37.4180, -5.8931 } },
            { "PMI", new[] { 39.5517, 2.7388 } },   { "LIS", new[] { 38.7813, -9.1359 } },  { "OPO", new[] { 41.2481, -8.6814 } },
            { "FCO", new[] { 41.8003, 12.2389 } },  { "MXP", new[] { 45.6306, 8.7281 } },   { "BGY", new[] { 45.6739, 9.7042 } },
            { "LIN", new[] { 45.4451, 9.2767 } },   { "BLQ", new[] { 44.5354, 11.2887 } },  { "VCE", new[] { 45.5053, 12.3519 } },
            { "NAP", new[] { 40.8860, 14.2908 } },  { "CTA", new[] { 37.4668, 15.0664 } },  { "PMO", new[] { 38.1760, 13.0910 } },
            { "BRI", new[] { 41.1389, 16.7606 } },  { "TRN", new[] { 45.2008, 7.6496 } },   { "VRN", new[] { 45.3957, 10.8885 } },
            { "PSA", new[] { 43.6839, 10.3927 } },  { "MLA", new[] { 35.8575, 14.4775 } },  { "ATH", new[] { 37.9364, 23.9445 } },
            { "SKG", new[] { 40.5197, 22.9709 } },  { "HER", new[] { 35.3397, 25.1803 } },

            // Doğu Avrupa, Balkanlar ve Baltık (Macaristan, Çekya, Polonya, Romanya, Bulgaristan, Sırbistan, Bosna, Kosova, Arnavutluk, Moldova...)
            { "BUD", new[] { 47.4369, 19.2556 } },  { "DEB", new[] { 47.4889, 21.6153 } },  { "PRG", new[] { 50.1008, 14.2600 } },
            { "BRQ", new[] { 49.1513, 16.6944 } },  { "BTS", new[] { 48.1702, 17.2127 } },  { "WAW", new[] { 52.1657, 20.9671 } },
            { "KRK", new[] { 50.0777, 19.7848 } },  { "KTW", new[] { 50.4743, 19.0800 } },  { "GDN", new[] { 54.3776, 18.4662 } },
            { "WRO", new[] { 51.1027, 16.8858 } },  { "POZ", new[] { 52.4210, 16.8263 } },  { "OTP", new[] { 44.5711, 26.0850 } },
            { "CLJ", new[] { 46.7852, 23.6862 } },  { "CND", new[] { 44.3622, 28.4883 } },  { "IAS", new[] { 47.1785, 27.6206 } },
            { "TSR", new[] { 45.8099, 21.3379 } },  { "SOF", new[] { 42.6952, 23.4062 } },  { "VAR", new[] { 43.2321, 27.8251 } },
            { "BOJ", new[] { 42.5696, 27.5152 } },  { "PDV", new[] { 42.0678, 24.8508 } },  { "BEG", new[] { 44.8184, 20.3091 } },
            { "INI", new[] { 43.3373, 21.8537 } },  { "SJJ", new[] { 43.8246, 18.3315 } },  { "TZL", new[] { 44.4587, 18.7248 } },
            { "OMO", new[] { 43.2829, 17.8459 } },  { "BNX", new[] { 44.9414, 17.2975 } },  { "ZAG", new[] { 45.7429, 16.0688 } },
            { "DBV", new[] { 42.5614, 18.2682 } },  { "SPU", new[] { 43.5389, 16.2980 } },  { "LJU", new[] { 46.2237, 14.4576 } },
            { "SKP", new[] { 41.9616, 21.6214 } },  { "OHD", new[] { 41.1800, 20.7423 } },  { "PRN", new[] { 42.5728, 21.0358 } },
            { "TIA", new[] { 41.4147, 19.7206 } },  { "TGD", new[] { 42.3594, 19.2519 } },  { "TIV", new[] { 42.4047, 18.7233 } },
            { "RMO", new[] { 46.9277, 28.9310 } },  { "KIV", new[] { 46.9277, 28.9310 } },  { "RIX", new[] { 56.9236, 23.9711 } },
            { "VNO", new[] { 54.6341, 25.2858 } },  { "TLL", new[] { 59.4133, 24.8328 } },  { "IEV", new[] { 50.4019, 30.4519 } },
            { "KBP", new[] { 50.3450, 30.8947 } },  { "ODS", new[] { 46.4268, 30.6765 } },  { "LWO", new[] { 49.8125, 23.9561 } },
            { "MSQ", new[] { 53.8825, 28.0307 } },

            // Rusya, Kafkasya ve Orta Asya (BDT)
            { "VKO", new[] { 55.5915, 37.2615 } },  { "SVO", new[] { 55.9726, 37.4146 } },  { "DME", new[] { 55.4088, 37.9063 } },
            { "MOW", new[] { 55.7558, 37.6173 } },  { "LED", new[] { 59.8003, 30.2625 } },  { "KZN", new[] { 55.6062, 49.2787 } },
            { "UFA", new[] { 54.5575, 55.8744 } },  { "AER", new[] { 43.4499, 39.9566 } },  { "MRV", new[] { 44.2251, 43.0819 } },
            { "ROV", new[] { 47.4939, 39.9247 } },  { "KRR", new[] { 45.0347, 39.1705 } },  { "GRO", new[] { 43.3883, 45.7000 } },
            { "MCX", new[] { 42.8168, 47.6523 } },  { "SVX", new[] { 56.7431, 60.8027 } },  { "KUF", new[] { 53.5049, 50.1643 } },
            { "GYD", new[] { 40.4675, 50.0467 } },  { "GNJ", new[] { 40.7377, 46.3176 } },  { "KVD", new[] { 40.7377, 46.3176 } },
            { "NAJ", new[] { 39.1888, 45.4584 } },  { "LLK", new[] { 38.7464, 48.8180 } },  { "TBS", new[] { 41.6692, 44.9547 } },
            { "BUS", new[] { 41.6103, 41.5997 } },  { "KUT", new[] { 42.1766, 42.4826 } },  { "EVN", new[] { 40.1473, 44.3959 } },
            { "TAS", new[] { 41.2579, 69.2812 } },  { "SKD", new[] { 39.7005, 66.9838 } },  { "BHK", new[] { 39.7750, 64.4833 } },
            { "UGC", new[] { 41.5843, 60.6417 } },  { "FEG", new[] { 40.3588, 71.7450 } },  { "NMA", new[] { 40.9846, 71.5567 } },
            { "ALA", new[] { 43.3521, 77.0405 } },  { "NQZ", new[] { 51.0222, 71.4669 } },  { "TSE", new[] { 51.0222, 71.4669 } },
            { "CIT", new[] { 42.3642, 69.4789 } },  { "SCO", new[] { 43.8601, 51.0920 } },  { "GUW", new[] { 47.1219, 51.8214 } },
            { "AKX", new[] { 50.2458, 57.2067 } },  { "HSA", new[] { 43.3111, 68.5503 } },  { "BSZ", new[] { 43.0613, 74.4776 } },
            { "FRU", new[] { 43.0613, 74.4776 } },  { "OSS", new[] { 40.6090, 72.7933 } },  { "DYU", new[] { 38.5433, 68.8250 } },
            { "ASB", new[] { 37.9868, 58.3610 } },

            // Ortadoğu, Körfez ve Kuzey Afrika
            { "JED", new[] { 21.6796, 39.1565 } },  { "MED", new[] { 24.5534, 39.7051 } },  { "RUH", new[] { 24.9576, 46.6988 } },
            { "DMM", new[] { 26.4712, 49.7979 } },  { "TIF", new[] { 21.4834, 40.5443 } },  { "ELQ", new[] { 26.3028, 43.7744 } },
            { "YNB", new[] { 24.1442, 38.0633 } },  { "AHB", new[] { 18.2404, 42.6566 } },  { "TUU", new[] { 28.3654, 36.6189 } },
            { "DXB", new[] { 25.2532, 55.3657 } },  { "SHJ", new[] { 25.3286, 55.5172 } },  { "AUH", new[] { 24.4330, 54.6511 } },
            { "DWC", new[] { 24.8964, 55.1614 } },  { "DOH", new[] { 25.2731, 51.6081 } },  { "KWI", new[] { 29.2266, 47.9689 } },
            { "BAH", new[] { 26.2708, 50.6336 } },  { "MCT", new[] { 23.5933, 58.2844 } },  { "IKA", new[] { 35.4161, 51.1522 } },
            { "THR", new[] { 35.6892, 51.3134 } },  { "TBZ", new[] { 38.1339, 46.2350 } },  { "OMH", new[] { 37.6681, 45.0686 } },
            { "MHD", new[] { 36.2352, 59.6410 } },  { "SYZ", new[] { 29.5392, 52.5898 } },  { "ISF", new[] { 32.7508, 51.8613 } },
            { "BGW", new[] { 33.2625, 44.2346 } },  { "EBL", new[] { 36.2376, 43.9632 } },  { "NJF", new[] { 31.9897, 44.4042 } },
            { "BSR", new[] { 30.5491, 47.6621 } },  { "ISU", new[] { 35.5617, 45.3167 } },  { "AMM", new[] { 31.7226, 35.9932 } },
            { "AQJ", new[] { 29.6116, 35.0181 } },  { "BEY", new[] { 33.8209, 35.4884 } },  { "DAM", new[] { 33.4115, 36.5156 } },
            { "ALP", new[] { 36.1807, 37.2244 } },  { "TLV", new[] { 32.0114, 34.8867 } },  { "CAI", new[] { 30.1219, 31.4056 } },
            { "SPX", new[] { 30.1097, 30.8944 } },  { "ALY", new[] { 30.9177, 29.6964 } },  { "HBE", new[] { 30.9177, 29.6964 } },
            { "SSH", new[] { 27.9773, 34.3950 } },  { "HRG", new[] { 27.1783, 33.7994 } },  { "LXR", new[] { 25.6710, 32.7066 } },
            { "ASW", new[] { 23.9644, 32.8200 } },  { "ALG", new[] { 36.6910, 3.2154 } },  { "ORN", new[] { 35.6239, -0.6212 } },
            { "CZL", new[] { 36.2760, 6.6204 } },   { "TUN", new[] { 36.8510, 10.2272 } },  { "TIP", new[] { 32.6635, 13.1590 } },
            { "MJI", new[] { 32.8941, 13.2760 } },  { "BEN", new[] { 32.0968, 20.2695 } },  { "CMN", new[] { 33.3675, -7.5898 } },
            { "RAK", new[] { 31.6069, -8.0363 } },  { "TNG", new[] { 35.7269, -5.9169 } }
        };

        // AirmilesCalculator.com standart mil değerleri (Yön bağımsız: A-B ve B-A aynı mil değerine sahiptir; öncelik SAW, ESB, AYT)
        private static readonly Dictionary<string, int> _explicitRouteMiles = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
        {
            // Kullanıcının verdiği örnek: MAD-ESB ve ESB-GYD
            { "MAD-ESB", 1932 }, { "ESB-GYD", 903 },  { "SAW-MAD", 1726 }, { "SAW-GYD", 1077 }, { "AYT-GYD", 1126 },
            // Paris / Fransa
            { "CDG-ESB", 1612 }, { "SAW-CDG", 1419 }, { "SAW-ORY", 1422 }, { "SAW-LYS", 1265 }, { "ESB-LYS", 1456 },
            { "SAW-MRS", 1244 }, { "SAW-NCE", 1140 }, { "SAW-BSL", 1164 }, { "ESB-BSL", 1353 },
            // Almanya / Avusturya / İsviçre / Benelüks / İngiltere
            { "SAW-FRA", 1181 }, { "ESB-FRA", 1364 }, { "SAW-MUC", 999 },  { "ESB-MUC", 1185 },
            { "SAW-BER", 1098 }, { "ESB-BER", 1270 }, { "SAW-DUS", 1289 }, { "ESB-DUS", 1474 },
            { "SAW-CGN", 1269 }, { "ESB-CGN", 1454 }, { "SAW-STR", 1117 }, { "ESB-STR", 1303 },
            { "SAW-HAM", 1255 }, { "ESB-HAM", 1431 }, { "SAW-HAJ", 1211 }, { "ESB-HAJ", 1390 },
            { "SAW-NUE", 1084 }, { "ESB-NUE", 1268 }, { "SAW-LEJ", 1116 }, { "SAW-VIE", 799 },
            { "ESB-VIE", 989 },  { "SAW-ZRH", 1118 }, { "ESB-ZRH", 1306 }, { "SAW-GVA", 1211 },
            { "ESB-GVA", 1400 }, { "SAW-AMS", 1396 }, { "ESB-AMS", 1581 }, { "SAW-RTM", 1403 },
            { "SAW-BRU", 1372 }, { "ESB-BRU", 1559 }, { "SAW-STN", 1568 }, { "ESB-STN", 1756 }, { "AYT-STN", 1828 },
            { "SAW-LGW", 1562 }, { "SAW-LHR", 1579 },
            // Orta & Doğu Avrupa / Balkanlar / İtalya / İskandinavya
            { "SAW-BUD", 682 },  { "ESB-BUD", 868 },  { "SAW-PRG", 958 },  { "ESB-PRG", 1140 },
            { "SAW-WAW", 872 },  { "ESB-WAW", 1033 }, { "SAW-OTP", 294 },  { "ESB-OTP", 470 },
            { "SAW-CLJ", 470 },  { "SAW-CND", 206 },  { "SAW-IAS", 447 },  { "SAW-RMO", 472 },  { "ESB-RMO", 524 },
            { "SAW-SOF", 331 },  { "ESB-SOF", 516 },  { "SAW-BEG", 524 },  { "ESB-BEG", 716 },
            { "SAW-SJJ", 594 },  { "ESB-SJJ", 787 },  { "AYT-SJJ", 772 },  { "SAW-TZL", 579 },  { "SAW-OMO", 612 },
            { "SAW-SKP", 415 },  { "ESB-SKP", 609 },  { "SAW-PRN", 463 },  { "ESB-PRN", 657 },  { "AYT-PRN", 635 },
            { "SAW-TIA", 493 },  { "ESB-TIA", 690 },  { "SAW-TGD", 537 },  { "SAW-TIV", 564 },  { "SAW-ZAG", 749 },
            { "SAW-FCO", 874 },  { "ESB-FCO", 1072 }, { "SAW-BGY", 1049 }, { "ESB-BGY", 1242 },
            { "SAW-MXP", 1081 }, { "SAW-BLQ", 955 },  { "SAW-BCN", 1412 }, { "ESB-BCN", 1609 },
            { "SAW-ATH", 366 },  { "SAW-SKG", 335 },  { "SAW-CPH", 1269 }, { "ESB-CPH", 1437 },
            { "SAW-ARN", 1364 }, { "ESB-ARN", 1503 },
            // Rusya / BDT / Kafkasya / Orta Asya
            { "SAW-VKO", 1082 }, { "ESB-VKO", 1106 }, { "AYT-VKO", 1335 }, { "SAW-SVO", 1108 },
            { "ESB-SVO", 1131 }, { "SAW-LED", 1316 }, { "ESB-LED", 1369 }, { "SAW-KZN", 1369 },
            { "SAW-AER", 569 },  { "ESB-AER", 475 },  { "SAW-TBS", 813 },  { "ESB-TBS", 636 },
            { "SAW-BUS", 646 },  { "ESB-BUS", 468 },  { "SAW-GNJ", 885 },  { "ESB-GNJ", 708 },
            { "SAW-NAJ", 844 },  { "ESB-NAJ", 662 },  { "SAW-TAS", 2067 }, { "ESB-TAS", 1892 },
            { "SAW-SKD", 1953 }, { "ESB-SKD", 1776 }, { "SAW-ALA", 2418 }, { "ESB-ALA", 2245 },
            { "SAW-NQZ", 2116 }, { "ESB-NQZ", 1955 }, { "SAW-BSZ", 2306 }, { "ESB-BSZ", 2132 },
            { "SAW-FRU", 2306 }, { "ESB-FRU", 2132 }, { "SAW-ASB", 1557 }, { "ESB-ASB", 1367 },
            // Ortadoğu / Körfez / Kuzey Afrika / Hac-Umre (JED/MED)
            { "SAW-JED", 1450 }, { "ESB-JED", 1338 }, { "AYT-JED", 1221 }, { "COV-JED", 1112 },
            { "GZT-JED", 1105 }, { "DIY-JED", 1152 }, { "KYA-JED", 1228 }, { "ASR-JED", 1219 },
            { "TZX-JED", 1344 }, { "ADB-JED", 1384 },
            { "SAW-MED", 1280 }, { "ESB-MED", 1158 }, { "AYT-MED", 1054 }, { "COV-MED", 934 },
            { "GZT-MED", 922 },  { "DIY-MED", 965 },  { "KYA-MED", 1054 }, { "ASR-MED", 1039 },
            { "TZX-MED", 1159 }, { "ADB-MED", 1222 },
            { "SAW-RUH", 1495 }, { "ESB-RUH", 1317 }, { "SAW-DMM", 1522 }, { "ESB-DMM", 1329 },
            { "SAW-DXB", 1844 }, { "ESB-DXB", 1665 }, { "SAW-SHJ", 1851 }, { "ESB-SHJ", 1672 },
            { "SAW-DOH", 1672 }, { "ESB-DOH", 1485 }, { "SAW-KWI", 1332 }, { "ESB-KWI", 1138 },
            { "SAW-BAH", 1574 }, { "ESB-BAH", 1385 }, { "SAW-IKA", 1248 }, { "ESB-IKA", 1054 },
            { "SAW-OMH", 852 },  { "ESB-OMH", 665 },  { "SAW-BGW", 985 },  { "ESB-BGW", 786 },
            { "SAW-EBL", 865 },  { "ESB-EBL", 668 },  { "SAW-ISU", 938 },  { "ESB-ISU", 740 },
            { "SAW-BSR", 1265 }, { "SAW-AMM", 735 },  { "ESB-AMM", 592 },  { "SAW-BEY", 597 },
            { "ESB-BEY", 456 },  { "AYT-BEY", 345 },  { "SAW-DAM", 644 },  { "ESB-DAM", 502 },
            { "SAW-ALP", 522 },  { "SAW-CAI", 752 },  { "ESB-CAI", 686 },  { "SAW-ALY", 690 },
            { "ESB-ALY", 638 },  { "SAW-SSH", 947 },  { "ESB-SSH", 866 },  { "SAW-HRG", 995 },
            { "ESB-HRG", 918 },  { "SAW-ALG", 1435 }, { "ESB-ALG", 1621 },
            // Kıbrıs (ECN) ve İç Hatlar (SAW, ESB, AYT Öncelikli)
            { "SAW-ECN", 450 },  { "ESB-ECN", 280 },  { "AYT-ECN", 194 },  { "COV-ECN", 155 },
            { "GZT-ECN", 262 },  { "HTY-ECN", 175 },  { "ADB-ECN", 408 },  { "TZX-ECN", 522 },
            { "SAW-ESB", 199 },  { "SAW-AYT", 287 },  { "SAW-ADB", 210 },  { "SAW-COV", 412 },
            { "SAW-TZX", 543 },  { "SAW-DLM", 285 },  { "SAW-BJV", 271 },  { "SAW-GZT", 513 },
            { "SAW-ASR", 362 },  { "SAW-DIY", 626 },  { "SAW-ERZ", 627 },  { "SAW-VAN", 763 },
            { "SAW-SZF", 374 },  { "SAW-KYA", 268 },  { "SAW-HTY", 495 },  { "SAW-MLX", 490 },
            { "SAW-EZS", 554 },  { "SAW-RZV", 580 },  { "SAW-KSY", 718 },  { "SAW-IGD", 769 },
            { "SAW-MQM", 666 },  { "SAW-BAL", 667 },  { "SAW-ADF", 539 },  { "SAW-OGU", 459 },
            { "SAW-YKO", 835 },  { "SAW-KCM", 476 },  { "SAW-AJI", 726 },  { "SAW-NKT", 734 },
            { "SAW-GNY", 576 },  { "SAW-ERC", 538 },  { "SAW-VAS", 402 },  { "SAW-NAV", 329 },
            { "SAW-DNZ", 220 },  { "SAW-EDO", 128 },  { "SAW-TJK", 380 },
            { "ESB-AYT", 237 },  { "ESB-ADB", 324 },  { "ESB-COV", 235 },  { "ESB-TZX", 363 },
            { "ESB-DLM", 315 },  { "ESB-BJV", 354 },  { "ESB-GZT", 315 },  { "ESB-DIY", 429 },
            { "ESB-ERZ", 442 },  { "ESB-VAN", 573 },  { "ESB-SZF", 198 },  { "ESB-HTY", 308 },
            { "ESB-MLX", 295 },  { "ESB-EZS", 356 },  { "ESB-RZV", 415 },  { "ESB-KSY", 531 },
            { "ESB-IGD", 574 },  { "ESB-MQM", 469 },  { "ESB-BAL", 470 },  { "ESB-ADF", 345 },
            { "ESB-OGU", 274 },  { "ESB-YKO", 640 },  { "ESB-KCM", 280 },  { "ESB-AJI", 536 },
            { "ESB-NKT", 541 },  { "ESB-GNY", 378 },  { "ESB-ERC", 346 },  { "ESB-BGG", 412 },
            { "ESB-MSR", 475 },  { "ESB-SXZ", 495 },  { "ESB-GZP", 268 },  { "ESB-CKZ", 347 },
            { "AYT-ADB", 222 },  { "AYT-COV", 236 },  { "AYT-TZX", 556 },  { "AYT-DIY", 522 },
            { "AYT-VAN", 687 },  { "AYT-ERZ", 585 },  { "AYT-GZT", 366 },  { "AYT-ASR", 290 }
        };

        public static string RoutePeaksFilePath
        {
            get { return Path.Combine(GroupFareWizardEngine.GetDataDirectory(), "wizard_route_peaks.tsv"); }
        }

        public static string RouteTaxesFilePath
        {
            get { return Path.Combine(GroupFareWizardEngine.GetDataDirectory(), "wizard_taxes_usd.tsv"); }
        }

        public static bool IsTurkishAirport(string airportCode)
        {
            if (string.IsNullOrWhiteSpace(airportCode))
                return false;
            return _turkishAirports.Contains(airportCode.Trim().ToUpperInvariant());
        }

        /// <summary>
        /// Sınıf (ResClass / FareBasis) koduna göre talebin kategorisini belirler:
        /// "6" ile başlıyorsa -> "Seri"
        /// "G" ile başlıyorsa -> "Hac/Umre"
        /// Bunlardan biri değilse -> "Münferit"
        /// </summary>
        public static string ClassifyGroupCategoryByClass(string resClass)
        {
            if (string.IsNullOrWhiteSpace(resClass))
                return "Münferit";

            string clean = resClass.Trim().ToUpperInvariant();
            if (clean.StartsWith("6", StringComparison.OrdinalIgnoreCase))
                return "Seri";
            if (clean.StartsWith("G", StringComparison.OrdinalIgnoreCase))
                return "Hac/Umre";
            return "Münferit";
        }

        /// <summary>
        /// İki havalimanı veya semiroute (örn. "MAD-ESB" veya "ESB-GYD") arasındaki uçuş milini (Statute Miles - AirmilesCalculator standardı) döndürür.
        /// </summary>
        public static int GetRouteMiles(string marketSemiRoute)
        {
            string norm = GroupFareWizardEngine.NormalizeMarketSemiRoute(marketSemiRoute);
            if (string.IsNullOrWhiteSpace(norm))
                return 500;

            string orig, dest;
            GroupFareWizardEngine.SplitSemiRoute(norm, out orig, out dest);
            if (string.IsNullOrEmpty(orig) || string.IsNullOrEmpty(dest))
                return 500;

            if (string.Equals(orig, dest, StringComparison.OrdinalIgnoreCase))
                return 0;

            string forwardKey = orig + "-" + dest;
            string reverseKey = dest + "-" + orig;

            int exactMiles;
            if (_explicitRouteMiles.TryGetValue(forwardKey, out exactMiles) && exactMiles > 0)
                return exactMiles;
            if (_explicitRouteMiles.TryGetValue(reverseKey, out exactMiles) && exactMiles > 0)
                return exactMiles;

            double[] c1, c2;
            if (_airportCoords.TryGetValue(orig, out c1) && _airportCoords.TryGetValue(dest, out c2))
            {
                return CalculateGreatCircleMiles(c1[0], c1[1], c2[0], c2[1]);
            }

            // Bilinmeyen meydan çifti için iç/dış hat varsayılan tahmini
            bool oTr = IsTurkishAirport(orig);
            bool dTr = IsTurkishAirport(dest);
            if (oTr && dTr)
                return 350;
            return 1150;
        }

        private static int CalculateGreatCircleMiles(double lat1Deg, double lon1Deg, double lat2Deg, double lon2Deg)
        {
            const double earthRadiusMiles = 3958.8; // AirmilesCalculator.com standart yerküre yarıçapı (statute miles)
            double dLat = DegreesToRadians(lat2Deg - lat1Deg);
            double dLon = DegreesToRadians(lon2Deg - lon1Deg);
            double rLat1 = DegreesToRadians(lat1Deg);
            double rLat2 = DegreesToRadians(lat2Deg);

            double a = Math.Sin(dLat / 2.0) * Math.Sin(dLat / 2.0) +
                       Math.Cos(rLat1) * Math.Cos(rLat2) *
                       Math.Sin(dLon / 2.0) * Math.Sin(dLon / 2.0);
            double c = 2.0 * Math.Atan2(Math.Sqrt(a), Math.Sqrt(Math.Max(0.0, 1.0 - a)));
            return Math.Max(25, (int)Math.Round(earthRadiusMiles * c, MidpointRounding.AwayFromZero));
        }

        private static double DegreesToRadians(double deg)
        {
            return deg * (Math.PI / 180.0);
        }

        /// <summary>
        /// Bir talebin tüm parkurlarına bakarak (örn. MAD-ESB + ESB-GYD) her segmentin mil oranını (Proration Share) hesaplar.
        /// Özellikle yurtdışı bir noktadan çıkıp Türkiye aktarmalı başka bir yurtdışı noktasına giden taleplerde
        /// ücreti segment sayısına eşit bölmek yerine uçuş mili oranında paylaştırır.
        /// </summary>
        public static double[] CalculateMileageProrationShares(IList<string> segmentRoutes, out int[] segmentMiles, out int totalMiles, out bool isIntlToIntlConnection)
        {
            isIntlToIntlConnection = false;
            totalMiles = 0;
            if (segmentRoutes == null || segmentRoutes.Count == 0)
            {
                segmentMiles = new int[0];
                return new double[0];
            }

            int n = segmentRoutes.Count;
            segmentMiles = new int[n];
            double[] shares = new double[n];

            List<string> origins = new List<string>();
            List<string> dests = new List<string>();

            for (int i = 0; i < n; i++)
            {
                string norm = GroupFareWizardEngine.NormalizeMarketSemiRoute(segmentRoutes[i]);
                string o, d;
                GroupFareWizardEngine.SplitSemiRoute(norm, out o, out d);
                origins.Add(o);
                dests.Add(d);

                int m = GetRouteMiles(norm);
                segmentMiles[i] = m > 0 ? m : 500;
                totalMiles += segmentMiles[i];
            }

            // Yurtdışı bir noktadan çıkıp başka bir yurtdışı noktasına gitme kontrolü (Örn: MAD-ESB + ESB-GYD)
            if (n >= 2)
            {
                for (int i = 0; i < n - 1; i++)
                {
                    string o1 = origins[i];
                    string d1 = dests[i];
                    string o2 = origins[i + 1];
                    string d2 = dests[i + 1];

                    // İlk bacak yurtdışı çıkışlı (!IsTurkish(o1)) ve ikinci bacak yurtdışı varışlı (!IsTurkish(d2)) ise
                    // veya iki bacağın milleri birbirinden farklıysa
                    if (!string.IsNullOrEmpty(o1) && !string.IsNullOrEmpty(d2) &&
                        !IsTurkishAirport(o1) && !IsTurkishAirport(d2))
                    {
                        isIntlToIntlConnection = true;
                        break;
                    }
                    if (!string.IsNullOrEmpty(d1) && !string.IsNullOrEmpty(o2) &&
                        string.Equals(d1, o2, StringComparison.OrdinalIgnoreCase) &&
                        Math.Abs(segmentMiles[i] - segmentMiles[i + 1]) >= 25)
                    {
                        isIntlToIntlConnection = true;
                        break;
                    }
                }
            }

            if (totalMiles <= 0)
            {
                for (int i = 0; i < n; i++)
                    shares[i] = 1.0 / n;
                return shares;
            }

            // Her zaman mil oranına göre paylaştır (Aynı parkurun gidiş-dönüşünde mil eşit olduğu için doğal olarak %50-%50 olur;
            // MAD-ESB + ESB-GYD gibi farklı uzunluktaki parkurlarda ise 1932/2835 = %68.15 ve 903/2835 = %31.85 olur!)
            for (int i = 0; i < n; i++)
            {
                shares[i] = (double)segmentMiles[i] / totalMiles;
            }

            return shares;
        }

        public static double[] CalculateMileageProrationShares(IList<string> segmentRoutes, out int[] segmentMiles, out int totalMiles)
        {
            bool isIntlToIntl;
            return CalculateMileageProrationShares(segmentRoutes, out segmentMiles, out totalMiles, out isIntlToIntl);
        }

        /// <summary>
        /// Sistemde kayıtlı tüm bilinen Türkiye çıkışlı/varışlı parkurların mil listesini döndürür.
        /// Sıralama Önceliği:
        /// 1) SAW Çıkışlı ve Varışlı Parkurlar (SAW-XXX ve XXX-SAW)
        /// 2) ESB Çıkışlı ve Varışlı Parkurlar (ESB-XXX ve XXX-ESB)
        /// 3) AYT Çıkışlı ve Varışlı Parkurlar (AYT-XXX ve XXX-AYT)
        /// 4) Diğer Aktif Parkurlar (COV, ADB, TZX vb. — ADA kapatıldığı için dahil edilmez)
        /// </summary>
        public static List<KeyValuePair<string, int>> GetAllKnownRouteMilesCatalog()
        {
            List<KeyValuePair<string, int>> list = new List<KeyValuePair<string, int>>();
            HashSet<string> added = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // 1. Önce açıkça tanımlanmış gerçek AJet parkurlarının hem Gidiş (A-B) hem Dönüş (B-A) yönlerini ekle
            foreach (var kv in _explicitRouteMiles)
            {
                if (kv.Key.IndexOf("ADA", StringComparison.OrdinalIgnoreCase) >= 0)
                    continue;

                if (added.Add(kv.Key))
                    list.Add(new KeyValuePair<string, int>(kv.Key, kv.Value));

                string o, d;
                GroupFareWizardEngine.SplitSemiRoute(kv.Key, out o, out d);
                if (!string.IsNullOrEmpty(o) && !string.IsNullOrEmpty(d))
                {
                    string rev = d + "-" + o;
                    if (added.Add(rev))
                        list.Add(new KeyValuePair<string, int>(rev, kv.Value));
                }
            }

            // 2. Öncelik sırasıyla (1: SAW, 2: ESB, 3: AYT, 4: COV/ADB/TZX) ~5 saat menzildeki tüm meydanlar için Çıkış ve Varış yönlerini tamamla
            string[] priorityHubs = new string[] { "SAW", "ESB", "AYT", "COV", "ADB", "TZX" };
            foreach (string hub in priorityHubs)
            {
                foreach (string apt in _airportCoords.Keys.OrderBy(k => k, StringComparer.OrdinalIgnoreCase))
                {
                    if (string.Equals(hub, apt, StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(apt, "ADA", StringComparison.OrdinalIgnoreCase))
                        continue;

                    string depKey = hub + "-" + apt;
                    string arrKey = apt + "-" + hub;
                    int m = GetRouteMiles(depKey);
                    if (m > 0 && m <= 2600) // ~5-5.5 saat menzil (2600 mil)
                    {
                        if (added.Add(depKey))
                            list.Add(new KeyValuePair<string, int>(depKey, m));
                        if (added.Add(arrKey))
                            list.Add(new KeyValuePair<string, int>(arrKey, m));
                    }
                }
            }

            return list
                .OrderBy(x => GetRouteHubPriorityBucket(x.Key))
                .ThenBy(x => x.Key, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        public static int GetRouteHubPriorityBucket(string semiRoute)
        {
            string o, d;
            GroupFareWizardEngine.SplitSemiRoute(semiRoute, out o, out d);
            bool isDom = IsTurkishAirport(o) && IsTurkishAirport(d) &&
                         !string.Equals(o, "ECN", StringComparison.OrdinalIgnoreCase) &&
                         !string.Equals(d, "ECN", StringComparison.OrdinalIgnoreCase);

            // 1. Öncelik: SAW Çıkış / Varış (Önce Dış Hat + Kıbrıs, sonra İç Hat)
            if (string.Equals(o, "SAW", StringComparison.OrdinalIgnoreCase))
                return isDom ? 12 : 10;
            if (string.Equals(d, "SAW", StringComparison.OrdinalIgnoreCase))
                return isDom ? 13 : 11;

            // 2. Öncelik: ESB Çıkış / Varış (Önce Dış Hat + Kıbrıs, sonra İç Hat)
            if (string.Equals(o, "ESB", StringComparison.OrdinalIgnoreCase))
                return isDom ? 22 : 20;
            if (string.Equals(d, "ESB", StringComparison.OrdinalIgnoreCase))
                return isDom ? 23 : 21;

            // 3. Öncelik: AYT Çıkış / Varış (Önce Dış Hat + Kıbrıs, sonra İç Hat)
            if (string.Equals(o, "AYT", StringComparison.OrdinalIgnoreCase))
                return isDom ? 32 : 30;
            if (string.Equals(d, "AYT", StringComparison.OrdinalIgnoreCase))
                return isDom ? 33 : 31;

            // 4. Öncelik: COV, ADB, TZX ve diğer aktif hatlar
            return isDom ? 45 : 40;
        }

        // =====================================================================
        // RAMAZAN & KURBAN BAYRAMI KAYMA ALGILAMA VE HAFTANIN GÜNÜ (DOW) YARDIMCILARI
        // =====================================================================
        private static readonly List<ReligiousHolidayPeriod> _religiousHolidayPeriods = new List<ReligiousHolidayPeriod>
        {
            // RAMAZAN BAYRAMI (2023 - 2028)
            new ReligiousHolidayPeriod
            {
                HolidayCode = "RAMAZAN", Year = 2023,
                ArifeDate = new DateTime(2023, 4, 20), StartDate = new DateTime(2023, 4, 21), EndDate = new DateTime(2023, 4, 23),
                WaveStart = new DateTime(2023, 4, 17), WaveEnd = new DateTime(2023, 4, 26),
                DisplayName = "2023 Ramazan Bayramı"
            },
            new ReligiousHolidayPeriod
            {
                HolidayCode = "RAMAZAN", Year = 2024,
                ArifeDate = new DateTime(2024, 4, 9), StartDate = new DateTime(2024, 4, 10), EndDate = new DateTime(2024, 4, 12),
                WaveStart = new DateTime(2024, 4, 5), WaveEnd = new DateTime(2024, 4, 15),
                DisplayName = "2024 Ramazan Bayramı"
            },
            new ReligiousHolidayPeriod
            {
                HolidayCode = "RAMAZAN", Year = 2025,
                ArifeDate = new DateTime(2025, 3, 29), StartDate = new DateTime(2025, 3, 30), EndDate = new DateTime(2025, 4, 1),
                WaveStart = new DateTime(2025, 3, 26), WaveEnd = new DateTime(2025, 4, 6),
                DisplayName = "2025 Ramazan Bayramı"
            },
            new ReligiousHolidayPeriod
            {
                HolidayCode = "RAMAZAN", Year = 2026,
                ArifeDate = new DateTime(2026, 3, 19), StartDate = new DateTime(2026, 3, 20), EndDate = new DateTime(2026, 3, 22),
                WaveStart = new DateTime(2026, 3, 14), WaveEnd = new DateTime(2026, 3, 24),
                DisplayName = "2026 Ramazan Bayramı"
            },
            new ReligiousHolidayPeriod
            {
                HolidayCode = "RAMAZAN", Year = 2027,
                ArifeDate = new DateTime(2027, 3, 8), StartDate = new DateTime(2027, 3, 9), EndDate = new DateTime(2027, 3, 11),
                WaveStart = new DateTime(2027, 3, 4), WaveEnd = new DateTime(2027, 3, 15),
                DisplayName = "2027 Ramazan Bayramı"
            },
            new ReligiousHolidayPeriod
            {
                HolidayCode = "RAMAZAN", Year = 2028,
                ArifeDate = new DateTime(2028, 2, 25), StartDate = new DateTime(2028, 2, 26), EndDate = new DateTime(2028, 2, 28),
                WaveStart = new DateTime(2028, 2, 22), WaveEnd = new DateTime(2028, 3, 4),
                DisplayName = "2028 Ramazan Bayramı"
            },

            // KURBAN BAYRAMI (2023 - 2028)
            new ReligiousHolidayPeriod
            {
                HolidayCode = "KURBAN", Year = 2023,
                ArifeDate = new DateTime(2023, 6, 27), StartDate = new DateTime(2023, 6, 28), EndDate = new DateTime(2023, 7, 1),
                WaveStart = new DateTime(2023, 6, 23), WaveEnd = new DateTime(2023, 7, 3),
                DisplayName = "2023 Kurban Bayramı"
            },
            new ReligiousHolidayPeriod
            {
                HolidayCode = "KURBAN", Year = 2024,
                ArifeDate = new DateTime(2024, 6, 15), StartDate = new DateTime(2024, 6, 16), EndDate = new DateTime(2024, 6, 19),
                WaveStart = new DateTime(2024, 6, 12), WaveEnd = new DateTime(2024, 6, 24),
                DisplayName = "2024 Kurban Bayramı"
            },
            new ReligiousHolidayPeriod
            {
                HolidayCode = "KURBAN", Year = 2025,
                ArifeDate = new DateTime(2025, 6, 5), StartDate = new DateTime(2025, 6, 6), EndDate = new DateTime(2025, 6, 9),
                WaveStart = new DateTime(2025, 6, 2), WaveEnd = new DateTime(2025, 6, 12),
                DisplayName = "2025 Kurban Bayramı"
            },
            new ReligiousHolidayPeriod
            {
                HolidayCode = "KURBAN", Year = 2026,
                ArifeDate = new DateTime(2026, 5, 26), StartDate = new DateTime(2026, 5, 27), EndDate = new DateTime(2026, 5, 30),
                WaveStart = new DateTime(2026, 5, 22), WaveEnd = new DateTime(2026, 6, 2),
                DisplayName = "2026 Kurban Bayramı"
            },
            new ReligiousHolidayPeriod
            {
                HolidayCode = "KURBAN", Year = 2027,
                ArifeDate = new DateTime(2027, 5, 15), StartDate = new DateTime(2027, 5, 16), EndDate = new DateTime(2027, 5, 19),
                WaveStart = new DateTime(2027, 5, 12), WaveEnd = new DateTime(2027, 5, 24),
                DisplayName = "2027 Kurban Bayramı"
            },
            new ReligiousHolidayPeriod
            {
                HolidayCode = "KURBAN", Year = 2028,
                ArifeDate = new DateTime(2028, 5, 4), StartDate = new DateTime(2028, 5, 5), EndDate = new DateTime(2028, 5, 8),
                WaveStart = new DateTime(2028, 4, 30), WaveEnd = new DateTime(2028, 5, 11),
                DisplayName = "2028 Kurban Bayramı"
            }
        };

        public static List<ReligiousHolidayPeriod> GetAllReligiousHolidayPeriods()
        {
            return _religiousHolidayPeriods.ToList();
        }

        public static string GetTurkishDayOfWeekName(DayOfWeek dow)
        {
            switch (dow)
            {
                case DayOfWeek.Monday: return "Pazartesi";
                case DayOfWeek.Tuesday: return "Salı";
                case DayOfWeek.Wednesday: return "Çarşamba";
                case DayOfWeek.Thursday: return "Perşembe";
                case DayOfWeek.Friday: return "Cuma";
                case DayOfWeek.Saturday: return "Cumartesi";
                case DayOfWeek.Sunday: return "Pazar";
                default: return dow.ToString();
            }
        }

        /// <summary>
        /// Talep edilen uçuş tarihinin Ramazan veya Kurban Bayramı seyahat dalgasına (WaveStart..WaveEnd)
        /// denk gelip gelmediğini otomatik algılar ve "(Acente Ramazan Bayramını talep ediyor)" /
        /// "(Acente Kurban Bayramını talep ediyor)" tahmin notunu üretir.
        /// </summary>
        public static bool DetectReligiousHolidayMovement(
            DateTime? flightDate,
            out ReligiousHolidayPeriod matchedPeriod,
            out string agencyPredictionNote,
            out int offsetDaysFromArife)
        {
            matchedPeriod = null;
            agencyPredictionNote = "";
            offsetDaysFromArife = 0;

            if (!flightDate.HasValue)
                return false;

            DateTime dt = flightDate.Value.Date;
            foreach (ReligiousHolidayPeriod p in _religiousHolidayPeriods)
            {
                if (dt >= p.WaveStart.Date && dt <= p.WaveEnd.Date)
                {
                    matchedPeriod = p;
                    offsetDaysFromArife = (int)(dt - p.ArifeDate.Date).TotalDays;

                    string phaseDesc;
                    if (dt < p.ArifeDate.Date)
                        phaseDesc = string.Format(CultureInfo.InvariantCulture, "Bayram Öncesi Gidiş Hareketi (Arife'den {0} gün önce)", Math.Abs(offsetDaysFromArife));
                    else if (dt == p.ArifeDate.Date)
                        phaseDesc = "Arife Günü Hareketi";
                    else if (dt >= p.StartDate.Date && dt <= p.EndDate.Date)
                        phaseDesc = string.Format(CultureInfo.InvariantCulture, "Bayramın {0}. Günü Hareketi", (int)(dt - p.StartDate.Date).TotalDays + 1);
                    else
                        phaseDesc = string.Format(CultureInfo.InvariantCulture, "Bayram Sonrası Dönüş Hareketi (Bayram bitiminden +{0} gün)", (int)(dt - p.EndDate.Date).TotalDays);

                    if (string.Equals(p.HolidayCode, "RAMAZAN", StringComparison.OrdinalIgnoreCase))
                    {
                        agencyPredictionNote = string.Format(
                            CultureInfo.InvariantCulture,
                            "🌙 (Acente Ramazan Bayramını talep ediyor) — {0} [{1} | Resmi Bayram: {2:dd/MM/yyyy}-{3:dd/MM/yyyy}]",
                            p.DisplayName, phaseDesc, p.StartDate, p.EndDate);
                    }
                    else
                    {
                        agencyPredictionNote = string.Format(
                            CultureInfo.InvariantCulture,
                            "🕋 (Acente Kurban Bayramını talep ediyor) — {0} [{1} | Resmi Bayram: {2:dd/MM/yyyy}-{3:dd/MM/yyyy}]",
                            p.DisplayName, phaseDesc, p.StartDate, p.EndDate);
                    }
                    return true;
                }
            }

            return false;
        }

        /// <summary>
        /// Belirli bir bayramın ("RAMAZAN" veya "KURBAN") talep yılından önceki yıllardaki (örn. 2026, 2025, 2024)
        /// gerçek bayram dönemlerini döndürür.
        /// </summary>
        public static List<ReligiousHolidayPeriod> GetPastReligiousHolidayPeriods(string holidayCode, int requestYear)
        {
            if (string.IsNullOrWhiteSpace(holidayCode))
                return new List<ReligiousHolidayPeriod>();

            return _religiousHolidayPeriods
                .Where(p => string.Equals(p.HolidayCode, holidayCode, StringComparison.OrdinalIgnoreCase) && p.Year < requestYear)
                .OrderByDescending(p => p.Year)
                .ToList();
        }

        /// <summary>
        /// Verilen bir tarihin herhangi bir yıldaki Ramazan veya Kurban Bayramı seyahat dalgası içinde olup olmadığını kontrol eder.
        /// </summary>
        public static bool IsDateInReligiousHolidayWave(DateTime date, out ReligiousHolidayPeriod period)
        {
            period = null;
            DateTime dt = date.Date;
            foreach (ReligiousHolidayPeriod p in _religiousHolidayPeriods)
            {
                if (dt >= p.WaveStart.Date && dt <= p.WaveEnd.Date)
                {
                    period = p;
                    return true;
                }
            }
            return false;
        }

        // =====================================================================
        // HAT BAZLI PEAK (TATİL / BAYRAM) TARİH YÖNETİMİ
        // =====================================================================
        public static List<RoutePeakDateRule> LoadRoutePeakRules()
        {
            List<RoutePeakDateRule> list = new List<RoutePeakDateRule>();
            lock (_syncLock)
            {
                if (!File.Exists(RoutePeaksFilePath))
                {
                    list = GetDefaultSamplePeakRules();
                    SaveRoutePeakRules(list, false);
                    return list;
                }

                try
                {
                    string[] lines = File.ReadAllLines(RoutePeaksFilePath, Encoding.UTF8);
                    for (int i = 1; i < lines.Length; i++)
                    {
                        string line = lines[i];
                        if (string.IsNullOrWhiteSpace(line)) continue;
                        string[] p = line.Split('\t');
                        if (p.Length < 4) continue;

                        DateTime sDt, eDt;
                        if (!GroupFareWizardEngine.TryParseFlexibleDate(p[1], out sDt))
                            continue;
                        if (!GroupFareWizardEngine.TryParseFlexibleDate(p[2], out eDt))
                            eDt = sDt;

                        double prem = 15.0;
                        if (p.Length >= 5)
                            prem = GroupFareWizardEngine.ParseFlexibleDouble(p[4]);

                        list.Add(new RoutePeakDateRule
                        {
                            RouteOrAirport = NormalizeRouteOrAirportFilter(p[0]),
                            StartDate = sDt.Date,
                            EndDate = eDt.Date < sDt.Date ? sDt.Date : eDt.Date,
                            PeakName = string.IsNullOrWhiteSpace(p[3]) ? "Peak Dönem" : p[3].Trim(),
                            PremiumPct = prem >= 0 ? prem : 15.0
                        });
                    }

                    // Eski 4 satırlık örnek dosya kalmışsa 2026-2027-2028 tam AJet Peak kataloğuna otomatik yükselt
                    if (list.Count < 30)
                    {
                        list = GetDefaultSamplePeakRules();
                        SaveRoutePeakRules(list, false);
                    }
                }
                catch { }
            }
            return list;
        }

        public static void SaveRoutePeakRules(List<RoutePeakDateRule> rules, bool notifyShared = true)
        {
            lock (_syncLock)
            {
                try
                {
                    StringBuilder sb = new StringBuilder();
                    sb.AppendLine("ROUTE_OR_AIRPORT\tSTART_DATE\tEND_DATE\tPEAK_NAME\tPREMIUM_PCT");
                    if (rules != null)
                    {
                        foreach (RoutePeakDateRule r in rules)
                        {
                            if (r == null || string.IsNullOrWhiteSpace(r.RouteOrAirport)) continue;
                            sb.Append(CleanCell(NormalizeRouteOrAirportFilter(r.RouteOrAirport))).Append('\t')
                              .Append(r.StartDate.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)).Append('\t')
                              .Append(r.EndDate.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)).Append('\t')
                              .Append(CleanCell(r.PeakName)).Append('\t')
                              .Append(r.PremiumPct.ToString("0.#", CultureInfo.InvariantCulture)).AppendLine();
                        }
                    }
                    File.WriteAllText(RoutePeaksFilePath, sb.ToString(), Encoding.UTF8);
                }
                catch { }
            }
            if (notifyShared)
            {
            }
        }

        public static string NormalizeRouteOrAirportFilter(string raw)
        {
            if (string.IsNullOrEmpty(raw))
                return "GENEL";
            if (raw.Length == 3 && IsAsciiUpper(raw[0]) && IsAsciiUpper(raw[1]) && IsAsciiUpper(raw[2]))
                return raw;
            if (raw == "GENEL")
                return "GENEL";
            if (raw.Length == 7 && raw[3] == '-' &&
                IsAsciiUpper(raw[0]) && IsAsciiUpper(raw[1]) && IsAsciiUpper(raw[2]) &&
                IsAsciiUpper(raw[4]) && IsAsciiUpper(raw[5]) && IsAsciiUpper(raw[6]))
                return raw;

            if (string.IsNullOrWhiteSpace(raw))
                return "GENEL";
            string s = raw.Trim().ToUpperInvariant()
                .Replace("İ", "I").Replace("Ş", "S").Replace("Ğ", "G")
                .Replace("Ü", "U").Replace("Ö", "O").Replace("Ç", "C");

            if (s == "TUMU" || s == "ALL" || s == "GENEL" || s == "*")
                return "GENEL";

            // Eğer 3 harfli meydan koduysa (örn. BUD, CDG, VIE)
            if (s.Length == 3 && IsAsciiUpper(s[0]) && IsAsciiUpper(s[1]) && IsAsciiUpper(s[2]))
                return s;

            // Eğer virgül/slash ile ayrılmış çoklu meydan koduysa (örn. FRA,MUC,DUS)
            if (s.Contains(",") || s.Contains("/"))
            {
                string[] parts = s.Split(new char[] { ',', '/', ';' }, StringSplitOptions.RemoveEmptyEntries)
                    .Select(x => x.Trim())
                    .Where(x => x.Length > 0)
                    .ToArray();
                if (parts.Length > 1 && parts.All(x => Regex.IsMatch(x, @"^[A-Z]{3}$")))
                    return string.Join(",", parts);
            }

            // Eğer semiroute ise (örn. SAW-BUD veya SAWBUD)
            return GroupFareWizardEngine.NormalizeMarketSemiRoute(s);
        }

        public static bool MatchRoutePeak(
            string marketSemiRoute,
            DateTime? flightDate,
            List<RoutePeakDateRule> rules,
            out List<RoutePeakDateRule> matchedRules,
            out string peakSummaryBadge,
            out double recommendedPeakPremiumPct)
        {
            matchedRules = new List<RoutePeakDateRule>();
            peakSummaryBadge = "";
            recommendedPeakPremiumPct = 0.0;

            if (!flightDate.HasValue)
                return false;
            if (rules == null)
                rules = LoadRoutePeakRules();
            if (rules == null || rules.Count == 0)
                return false;

            DateTime dt = flightDate.Value.Date;
            string normRoute = GroupFareWizardEngine.NormalizeMarketSemiRoute(marketSemiRoute);
            string orig, dest;
            GroupFareWizardEngine.SplitSemiRoute(normRoute, out orig, out dest);

            foreach (RoutePeakDateRule r in rules)
            {
                if (r == null) continue;
                if (dt < r.StartDate.Date || dt > r.EndDate.Date)
                    continue;

                string filter = NormalizeRouteOrAirportFilter(r.RouteOrAirport);
                bool routeMatch = false;
                if (filter == "GENEL")
                {
                    routeMatch = true;
                }
                else if (filter.Length == 3)
                {
                    // Meydan bazlı eşleşme: Örn "BUD" girildiyse hem SAW-BUD, ESB-BUD hem BUD-SAW, BUD-ESB eşleşir!
                    routeMatch = string.Equals(orig, filter, StringComparison.OrdinalIgnoreCase) ||
                                 string.Equals(dest, filter, StringComparison.OrdinalIgnoreCase);
                }
                else if (filter.Contains(","))
                {
                    string[] codes = filter.Split(new char[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
                    foreach (string code in codes)
                    {
                        string c = code.Trim();
                        if (string.Equals(orig, c, StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(dest, c, StringComparison.OrdinalIgnoreCase))
                        {
                            routeMatch = true;
                            break;
                        }
                    }
                }
                else
                {
                    // Parkur bazlı eşleşme (veya ters yönü)
                    string revRoute = (!string.IsNullOrEmpty(orig) && !string.IsNullOrEmpty(dest)) ? (dest + "-" + orig) : "";
                    routeMatch = string.Equals(normRoute, filter, StringComparison.OrdinalIgnoreCase) ||
                                 string.Equals(revRoute, filter, StringComparison.OrdinalIgnoreCase);
                }

                if (routeMatch)
                {
                    matchedRules.Add(r);
                    if (r.PremiumPct > recommendedPeakPremiumPct)
                        recommendedPeakPremiumPct = r.PremiumPct;
                }
            }

            if (matchedRules.Count == 0)
                return false;

            List<string> labels = matchedRules
                .Select(x => string.Format(CultureInfo.InvariantCulture, "{0}: {1} ({2})", x.RouteOrAirport, x.PeakName, x.FormattedDateRange))
                .Distinct()
                .ToList();
            peakSummaryBadge = "🔥 PEAK: " + string.Join(" | ", labels.ToArray());
            return true;
        }

        public static bool MatchRoutePeak(
            string marketSemiRoute,
            DateTime? flightDate,
            List<RoutePeakDateRule> rules,
            out string peakReason,
            out RoutePeakDateRule matchedPeakRule)
        {
            List<RoutePeakDateRule> matchedList;
            string badge;
            double prem;
            bool ok = MatchRoutePeak(marketSemiRoute, flightDate, rules, out matchedList, out badge, out prem);
            if (!ok || matchedList == null || matchedList.Count == 0)
            {
                peakReason = "";
                matchedPeakRule = null;
                return false;
            }

            matchedPeakRule = matchedList
                .OrderByDescending(x => x.PremiumPct)
                .FirstOrDefault();
            List<string> labels = matchedList
                .Select(x => string.Format(CultureInfo.InvariantCulture, "{0}: {1} ({2})", x.RouteOrAirport, x.PeakName, x.FormattedDateRange))
                .Distinct()
                .ToList();
            peakReason = string.Join(" | ", labels.ToArray());
            return true;
        }

        private static void AddAirportsPeakRules(
            List<RoutePeakDateRule> list,
            string[] airports,
            DateTime startDate,
            DateTime endDate,
            string peakName,
            double premiumPct)
        {
            if (airports == null) return;
            foreach (string ap in airports)
            {
                if (string.IsNullOrWhiteSpace(ap)) continue;
                list.Add(new RoutePeakDateRule
                {
                    RouteOrAirport = ap.Trim().ToUpperInvariant(),
                    StartDate = startDate.Date,
                    EndDate = endDate.Date,
                    PeakName = peakName,
                    PremiumPct = premiumPct
                });
            }
        }

        /// <summary>
        /// AJet'in uçtuğu tüm meydanlar (Türkiye geneli + Kıbrıs + Avrupa + Balkanlar + Rusya/Kafkasya/Orta Asya + Orta Doğu/Körfez + Kuzey Afrika)
        /// için 2026, 2027 ve 2028 resmi tatil, dini bayram (Ramazan & Kurban), MEB sömestr/ara tatil, Paskalya, Pfingsten,
        /// Noel/Yılbaşı, Nevruz, Umre/Hac ve Gurbetçi sezonlarını içeren kapsamlı Peak Tarihler Kataloğu.
        /// </summary>
        public static List<RoutePeakDateRule> GetDefaultSamplePeakRules()
        {
            List<RoutePeakDateRule> list = new List<RoutePeakDateRule>();

            // =================================================================
            // 1. GENEL (TÜRKİYE & TÜM AJET ŞEBEKESİ: RAMAZAN, KURBAN, MEB, RESMİ TATİLLER)
            // =================================================================
            // --- 2026 GENEL ---
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2025, 12, 27), EndDate = new DateTime(2026, 1, 4), PeakName = "2026 Yılbaşı & Yeni Yıl Tatili Peak", PremiumPct = 20.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2026, 1, 16), EndDate = new DateTime(2026, 2, 2), PeakName = "2026 MEB Sömestr (Yarıyıl) Tatili Peak", PremiumPct = 20.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2026, 3, 14), EndDate = new DateTime(2026, 3, 24), PeakName = "2026 Ramazan Bayramı & MEB 2. Ara Tatil Birleşik Peak", PremiumPct = 25.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2026, 4, 22), EndDate = new DateTime(2026, 4, 26), PeakName = "2026 23 Nisan Ulusal Egemenlik Köprü Tatili Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2026, 4, 30), EndDate = new DateTime(2026, 5, 4), PeakName = "2026 1 Mayıs Emek Günü Uzun Hafta Sonu Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2026, 5, 15), EndDate = new DateTime(2026, 5, 20), PeakName = "2026 19 Mayıs Gençlik ve Spor Bayramı Köprü Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2026, 5, 22), EndDate = new DateTime(2026, 6, 2), PeakName = "2026 Kurban Bayramı Peak (Arife 26 Mayıs)", PremiumPct = 25.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2026, 7, 14), EndDate = new DateTime(2026, 7, 19), PeakName = "2026 15 Temmuz & Yüksek Yaz Sezonu Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2026, 8, 28), EndDate = new DateTime(2026, 9, 1), PeakName = "2026 30 Ağustos Zafer Bayramı & Yaz Dönüş Peak", PremiumPct = 18.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2026, 10, 28), EndDate = new DateTime(2026, 11, 1), PeakName = "2026 29 Ekim Cumhuriyet Bayramı Uzun Hafta Sonu Peak", PremiumPct = 18.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2026, 11, 13), EndDate = new DateTime(2026, 11, 22), PeakName = "2026 MEB Kasım (1. Dönem) Ara Tatili Peak", PremiumPct = 15.0 });

            // --- 2027 GENEL ---
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2026, 12, 26), EndDate = new DateTime(2027, 1, 4), PeakName = "2027 Yılbaşı & Yeni Yıl Tatili Peak", PremiumPct = 20.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2027, 1, 22), EndDate = new DateTime(2027, 2, 8), PeakName = "2027 MEB Sömestr (Yarıyıl) Tatili Peak", PremiumPct = 20.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2027, 3, 4), EndDate = new DateTime(2027, 3, 15), PeakName = "2027 Ramazan Bayramı Peak (Arife 8 Mart)", PremiumPct = 25.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2027, 3, 13), EndDate = new DateTime(2027, 3, 21), PeakName = "2027 MEB Mart (2. Dönem) Ara Tatili Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2027, 4, 22), EndDate = new DateTime(2027, 4, 26), PeakName = "2027 23 Nisan Ulusal Egemenlik Uzun Hafta Sonu Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2027, 4, 30), EndDate = new DateTime(2027, 5, 3), PeakName = "2027 1 Mayıs Hafta Sonu Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2027, 5, 12), EndDate = new DateTime(2027, 5, 24), PeakName = "2027 Kurban Bayramı & 19 Mayıs Birleşik Peak (Arife 15 Mayıs)", PremiumPct = 25.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2027, 7, 14), EndDate = new DateTime(2027, 7, 19), PeakName = "2027 15 Temmuz Köprü & Yaz Sezonu Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2027, 8, 27), EndDate = new DateTime(2027, 8, 31), PeakName = "2027 30 Ağustos Zafer Bayramı & Yaz Dönüş Peak", PremiumPct = 18.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2027, 10, 28), EndDate = new DateTime(2027, 11, 1), PeakName = "2027 29 Ekim Cumhuriyet Bayramı Uzun Hafta Sonu Peak", PremiumPct = 18.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2027, 11, 12), EndDate = new DateTime(2027, 11, 21), PeakName = "2027 MEB Kasım (1. Dönem) Ara Tatili Peak", PremiumPct = 15.0 });

            // --- 2028 GENEL ---
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2027, 12, 25), EndDate = new DateTime(2028, 1, 3), PeakName = "2028 Yılbaşı & Yeni Yıl Tatili Peak", PremiumPct = 20.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2028, 1, 21), EndDate = new DateTime(2028, 2, 7), PeakName = "2028 MEB Sömestr (Yarıyıl) Tatili Peak", PremiumPct = 20.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2028, 2, 22), EndDate = new DateTime(2028, 3, 4), PeakName = "2028 Ramazan Bayramı Peak (Arife 25 Şubat)", PremiumPct = 25.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2028, 4, 8), EndDate = new DateTime(2028, 4, 17), PeakName = "2028 MEB Nisan (2. Dönem) Ara Tatili Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2028, 4, 21), EndDate = new DateTime(2028, 4, 25), PeakName = "2028 23 Nisan Ulusal Egemenlik Hafta Sonu Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2028, 4, 30), EndDate = new DateTime(2028, 5, 11), PeakName = "2028 Kurban Bayramı & 1 Mayıs Birleşik Peak (Arife 4 Mayıs)", PremiumPct = 25.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2028, 5, 18), EndDate = new DateTime(2028, 5, 22), PeakName = "2028 19 Mayıs Gençlik ve Spor Bayramı Uzun Hafta Sonu Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2028, 7, 14), EndDate = new DateTime(2028, 7, 17), PeakName = "2028 15 Temmuz Hafta Sonu & Yaz Sezonu Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2028, 8, 25), EndDate = new DateTime(2028, 9, 3), PeakName = "2028 30 Ağustos Zafer Bayramı & Okul Açılış Dönüş Peak", PremiumPct = 18.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2028, 10, 27), EndDate = new DateTime(2028, 10, 31), PeakName = "2028 29 Ekim Cumhuriyet Bayramı Hafta Sonu Peak", PremiumPct = 18.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2028, 11, 10), EndDate = new DateTime(2028, 11, 19), PeakName = "2028 MEB Kasım (1. Dönem) Ara Tatili Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "GENEL", StartDate = new DateTime(2028, 12, 23), EndDate = new DateTime(2029, 1, 3), PeakName = "2028-2029 Yılbaşı & Yeni Yıl Tatili Peak", PremiumPct = 20.0 });

            // =================================================================
            // 2. MACARİSTAN (BUD) & ÇEKYA (PRG) & AVUSTURYA (VIE) - ORTA AVRUPA
            // =================================================================
            list.Add(new RoutePeakDateRule { RouteOrAirport = "BUD", StartDate = new DateTime(2026, 3, 13), EndDate = new DateTime(2026, 3, 16), PeakName = "2026 Budapeşte 15 Mart Ulusal Bayram Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "BUD", StartDate = new DateTime(2026, 10, 22), EndDate = new DateTime(2026, 11, 2), PeakName = "2026 Budapeşte 23 Ekim Ulusal Bayram & Sonbahar Tatili Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "BUD", StartDate = new DateTime(2027, 3, 12), EndDate = new DateTime(2027, 3, 16), PeakName = "2027 Budapeşte 15 Mart Ulusal Bayram Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "BUD", StartDate = new DateTime(2027, 10, 22), EndDate = new DateTime(2027, 11, 2), PeakName = "2027 Budapeşte 23 Ekim Cumhuriyet & Sonbahar Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "BUD", StartDate = new DateTime(2028, 3, 11), EndDate = new DateTime(2028, 3, 16), PeakName = "2028 Budapeşte 15 Mart Ulusal Bayram Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "BUD", StartDate = new DateTime(2028, 10, 20), EndDate = new DateTime(2028, 11, 2), PeakName = "2028 Budapeşte 23 Ekim Ulusal Bayram & Sonbahar Peak", PremiumPct = 15.0 });

            list.Add(new RoutePeakDateRule { RouteOrAirport = "PRG", StartDate = new DateTime(2026, 10, 24), EndDate = new DateTime(2026, 11, 1), PeakName = "2026 Prag 28 Ekim Çek Bağımsızlık & Sonbahar Tatili Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "PRG", StartDate = new DateTime(2027, 10, 23), EndDate = new DateTime(2027, 10, 31), PeakName = "2027 Prag 28 Ekim Çek Bağımsızlık & Sonbahar Tatili Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "PRG", StartDate = new DateTime(2028, 10, 25), EndDate = new DateTime(2028, 11, 1), PeakName = "2028 Prag 28 Ekim Çek Bağımsızlık & Sonbahar Tatili Peak", PremiumPct = 15.0 });

            list.Add(new RoutePeakDateRule { RouteOrAirport = "VIE", StartDate = new DateTime(2026, 10, 23), EndDate = new DateTime(2026, 11, 2), PeakName = "2026 Viyana 26 Ekim Ulusal Bayram & Herbstferien Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "VIE", StartDate = new DateTime(2027, 10, 22), EndDate = new DateTime(2027, 11, 2), PeakName = "2027 Viyana 26 Ekim Ulusal Bayram & Herbstferien Peak", PremiumPct = 15.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "VIE", StartDate = new DateTime(2028, 10, 25), EndDate = new DateTime(2028, 11, 2), PeakName = "2028 Viyana 26 Ekim Ulusal Bayram & Herbstferien Peak", PremiumPct = 15.0 });

            // =================================================================
            // 3. TÜM AVRUPA MEYDANLARI: PASKALYA, PFINGSTEN, GURBETÇİ YAZ & NOEL PAZARLARI
            // =================================================================
            string[] allEuropeAirports = new string[]
            {
                "FRA", "MUC", "BER", "DUS", "CGN", "STR", "HAM", "HAJ",
                "VIE", "ZRH", "GVA", "BSL", "AMS", "RTM", "BRU",
                "CDG", "LYS", "STN", "CPH", "ARN", "FCO", "BGY", "MAD", "BCN", "BUD", "PRG"
            };

            // Paskalya (Easter) 2026 (5 Nisan), 2027 (28 Mart), 2028 (16 Nisan)
            AddAirportsPeakRules(list, allEuropeAirports, new DateTime(2026, 3, 27), new DateTime(2026, 4, 12), "2026 Avrupa Paskalya (Osterferien / Easter) Tatili Peak", 18.0);
            AddAirportsPeakRules(list, allEuropeAirports, new DateTime(2027, 3, 20), new DateTime(2027, 4, 5), "2027 Avrupa Paskalya (Osterferien / Easter) Tatili Peak", 18.0);
            AddAirportsPeakRules(list, allEuropeAirports, new DateTime(2028, 4, 7), new DateTime(2028, 4, 23), "2028 Avrupa Paskalya (Osterferien / Easter) Tatili Peak", 18.0);

            // Pfingsten (Whitsun / Pfingstferien) 2026, 2027, 2028 (Almanya, Avusturya, İsviçre, Benelüks, Fransa)
            string[] dachBeneluxAirports = new string[]
            {
                "FRA", "MUC", "BER", "DUS", "CGN", "STR", "HAM", "HAJ",
                "VIE", "ZRH", "GVA", "BSL", "AMS", "RTM", "BRU", "CDG", "LYS"
            };
            AddAirportsPeakRules(list, dachBeneluxAirports, new DateTime(2026, 5, 22), new DateTime(2026, 6, 6), "2026 Avrupa Pfingsten (Pfingstferien / Bahar Tatili) Peak", 18.0);
            AddAirportsPeakRules(list, dachBeneluxAirports, new DateTime(2027, 5, 14), new DateTime(2027, 5, 29), "2027 Avrupa Pfingsten (Pfingstferien / Bahar Tatili) Peak", 18.0);
            AddAirportsPeakRules(list, dachBeneluxAirports, new DateTime(2028, 6, 2), new DateTime(2028, 6, 17), "2028 Avrupa Pfingsten (Pfingstferien / Bahar Tatili) Peak", 18.0);

            // Avrupa Okul Tatili & Gurbetçi Yaz Sezonu (Sommerferien) 2026, 2027, 2028
            AddAirportsPeakRules(list, allEuropeAirports, new DateTime(2026, 6, 26), new DateTime(2026, 9, 6), "2026 Avrupa Okul Tatili & Gurbetçi Yaz Sezonu Peak", 22.0);
            AddAirportsPeakRules(list, allEuropeAirports, new DateTime(2027, 6, 25), new DateTime(2027, 9, 5), "2027 Avrupa Okul Tatili & Gurbetçi Yaz Sezonu Peak", 22.0);
            AddAirportsPeakRules(list, allEuropeAirports, new DateTime(2028, 6, 23), new DateTime(2028, 9, 3), "2028 Avrupa Okul Tatili & Gurbetçi Yaz Sezonu Peak", 22.0);

            // Avrupa Sonbahar Tatili (Herbstferien / Toussaint / Half-Term) 2026, 2027, 2028
            AddAirportsPeakRules(list, dachBeneluxAirports, new DateTime(2026, 10, 10), new DateTime(2026, 11, 1), "2026 Avrupa Sonbahar Okul Tatili (Herbstferien) Peak", 15.0);
            AddAirportsPeakRules(list, dachBeneluxAirports, new DateTime(2027, 10, 9), new DateTime(2027, 11, 1), "2027 Avrupa Sonbahar Okul Tatili (Herbstferien) Peak", 15.0);
            AddAirportsPeakRules(list, dachBeneluxAirports, new DateTime(2028, 10, 14), new DateTime(2028, 11, 2), "2028 Avrupa Sonbahar Okul Tatili (Herbstferien) Peak", 15.0);

            // Avrupa Noel Pazarları, Christmas & Yılbaşı 2026, 2027, 2028
            AddAirportsPeakRules(list, allEuropeAirports, new DateTime(2026, 12, 18), new DateTime(2027, 1, 5), "2026-2027 Avrupa Noel Pazarları (Christmas) & Yılbaşı Peak", 20.0);
            AddAirportsPeakRules(list, allEuropeAirports, new DateTime(2027, 12, 18), new DateTime(2028, 1, 5), "2027-2028 Avrupa Noel Pazarları (Christmas) & Yılbaşı Peak", 20.0);
            AddAirportsPeakRules(list, allEuropeAirports, new DateTime(2028, 12, 16), new DateTime(2029, 1, 5), "2028-2029 Avrupa Noel Pazarları (Christmas) & Yılbaşı Peak", 20.0);

            // Münih Oktoberfest Özel Peak (MUC)
            list.Add(new RoutePeakDateRule { RouteOrAirport = "MUC", StartDate = new DateTime(2026, 9, 19), EndDate = new DateTime(2026, 10, 4), PeakName = "2026 Münih Oktoberfest & Alman Birliği Günü Peak", PremiumPct = 20.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "MUC", StartDate = new DateTime(2027, 9, 18), EndDate = new DateTime(2027, 10, 3), PeakName = "2027 Münih Oktoberfest & Alman Birliği Günü Peak", PremiumPct = 20.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "MUC", StartDate = new DateTime(2028, 9, 16), EndDate = new DateTime(2028, 10, 3), PeakName = "2028 Münih Oktoberfest & Alman Birliği Günü Peak", PremiumPct = 20.0 });

            // =================================================================
            // 4. BALKANLAR & DOĞU AVRUPA (SJJ, TZL, OMO, SKP, PRN, TIA, BEG, OTP, IAS, RMO)
            // =================================================================
            string[] balkanAirports = new string[] { "SJJ", "TZL", "OMO", "SKP", "PRN", "TIA", "BEG", "OTP", "IAS", "RMO" };
            // Ortodoks Paskalyası: 2026 (12 Nisan), 2027 (2 Mayıs), 2028 (16 Nisan)
            AddAirportsPeakRules(list, balkanAirports, new DateTime(2026, 4, 9), new DateTime(2026, 4, 15), "2026 Balkanlar Ortodoks Paskalyası & Bahar Peak", 15.0);
            AddAirportsPeakRules(list, balkanAirports, new DateTime(2027, 4, 29), new DateTime(2027, 5, 5), "2027 Balkanlar Ortodoks Paskalyası & 1 Mayıs Peak", 15.0);
            AddAirportsPeakRules(list, balkanAirports, new DateTime(2028, 4, 13), new DateTime(2028, 4, 19), "2028 Balkanlar Paskalya & Bahar Tatili Peak", 15.0);

            // Balkanlar Vizesiz Kültür Turları & Yaz/Diaspora Sezonu
            AddAirportsPeakRules(list, balkanAirports, new DateTime(2026, 6, 19), new DateTime(2026, 9, 6), "2026 Balkanlar Yaz Turizm & Diaspora Peak", 18.0);
            AddAirportsPeakRules(list, balkanAirports, new DateTime(2027, 6, 18), new DateTime(2027, 9, 5), "2027 Balkanlar Yaz Turizm & Diaspora Peak", 18.0);
            AddAirportsPeakRules(list, balkanAirports, new DateTime(2028, 6, 16), new DateTime(2028, 9, 3), "2028 Balkanlar Yaz Turizm & Diaspora Peak", 18.0);

            // =================================================================
            // 5. AZERBAYCAN, ORTA ASYA & İRAN: NEVRUZ BAYRAMI & ULUSAL PEAKLER
            //    (GYD, GNJ, NAJ, TAS, ALA, NQZ, BSZ, FRU, IKA, OMH, TBS)
            // =================================================================
            string[] novruzAirports = new string[] { "GYD", "GNJ", "NAJ", "TAS", "ALA", "NQZ", "BSZ", "FRU", "IKA", "OMH", "TBS" };
            AddAirportsPeakRules(list, novruzAirports, new DateTime(2026, 3, 18), new DateTime(2026, 3, 30), "2026 Nevruz (Novruz) Bayramı Resmi Tatil Peak", 25.0);
            AddAirportsPeakRules(list, novruzAirports, new DateTime(2027, 3, 18), new DateTime(2027, 3, 29), "2027 Nevruz (Novruz) Bayramı Resmi Tatil Peak", 25.0);
            AddAirportsPeakRules(list, novruzAirports, new DateTime(2028, 3, 18), new DateTime(2028, 3, 29), "2028 Nevruz (Novruz) Bayramı Resmi Tatil Peak", 25.0);

            // Azerbaycan Zafer & Bayrak Günü (8-9 Kasım)
            string[] azerbaijanAirports = new string[] { "GYD", "GNJ", "NAJ" };
            AddAirportsPeakRules(list, azerbaijanAirports, new DateTime(2026, 11, 6), new DateTime(2026, 11, 11), "2026 Azerbaycan Zafer Günü (8 Kasım) & Bayrak Günü Peak", 18.0);
            AddAirportsPeakRules(list, azerbaijanAirports, new DateTime(2027, 11, 5), new DateTime(2027, 11, 10), "2027 Azerbaycan Zafer Günü (8 Kasım) & Bayrak Günü Peak", 18.0);
            AddAirportsPeakRules(list, azerbaijanAirports, new DateTime(2028, 11, 4), new DateTime(2028, 11, 10), "2028 Azerbaycan Zafer Günü (8 Kasım) & Bayrak Günü Peak", 18.0);

            // =================================================================
            // 6. RUSYA (VKO, LED) & KAFKASYA (TBS): YENİ YIL, MAYIS TATİLLERİ & YAZ
            // =================================================================
            string[] russiaAirports = new string[] { "VKO", "LED" };
            AddAirportsPeakRules(list, russiaAirports, new DateTime(2025, 12, 27), new DateTime(2026, 1, 11), "2026 Rusya Yeni Yıl & Ortodoks Noel Resmi Tatili Peak", 22.0);
            AddAirportsPeakRules(list, russiaAirports, new DateTime(2026, 4, 29), new DateTime(2026, 5, 11), "2026 Rusya Mayıs Tatilleri (1 Mayıs & 9 Mayıs Zafer Günü) Peak", 20.0);
            AddAirportsPeakRules(list, russiaAirports, new DateTime(2026, 6, 11), new DateTime(2026, 6, 15), "2026 Rusya Günü (12 Haziran) & Beyaz Geceler Peak", 18.0);

            AddAirportsPeakRules(list, russiaAirports, new DateTime(2026, 12, 26), new DateTime(2027, 1, 10), "2027 Rusya Yeni Yıl & Ortodoks Noel Resmi Tatili Peak", 22.0);
            AddAirportsPeakRules(list, russiaAirports, new DateTime(2027, 4, 30), new DateTime(2027, 5, 11), "2027 Rusya Mayıs Tatilleri (1 Mayıs & 9 Mayıs Zafer Günü) Peak", 20.0);
            AddAirportsPeakRules(list, russiaAirports, new DateTime(2027, 6, 10), new DateTime(2027, 6, 14), "2027 Rusya Günü (12 Haziran) & Beyaz Geceler Peak", 18.0);

            AddAirportsPeakRules(list, russiaAirports, new DateTime(2027, 12, 25), new DateTime(2028, 1, 10), "2028 Rusya Yeni Yıl & Ortodoks Noel Resmi Tatili Peak", 22.0);
            AddAirportsPeakRules(list, russiaAirports, new DateTime(2028, 4, 28), new DateTime(2028, 5, 10), "2028 Rusya Mayıs Tatilleri (1 Mayıs & 9 Mayıs Zafer Günü) Peak", 20.0);
            AddAirportsPeakRules(list, russiaAirports, new DateTime(2028, 6, 9), new DateTime(2028, 6, 13), "2028 Rusya Günü (12 Haziran) & Beyaz Geceler Peak", 18.0);

            // =================================================================
            // 7. SUUDİ ARABİSTAN (JED, MED, RUH, DMM) - UMRE, RAMAZAN SON 10 GÜN & HAC
            // =================================================================
            string[] saudiAirports = new string[] { "JED", "MED", "RUH", "DMM" };
            // 2026 Ramazan Umresi & Kadir Gecesi (08-22 Mart 2026) + Hac Sezonu (10 Mayıs - 10 Haziran 2026) + Suudi Milli Günü (23 Eylül)
            AddAirportsPeakRules(list, saudiAirports, new DateTime(2026, 3, 5), new DateTime(2026, 3, 24), "2026 Ramazan Son 10 Gün (Kadir Gecesi) & Bayram Umresi Peak", 25.0);
            AddAirportsPeakRules(list, saudiAirports, new DateTime(2026, 5, 10), new DateTime(2026, 6, 10), "2026 Hac (Hajj) & Kurban Bayramı Kutsal Topraklar Peak", 28.0);
            AddAirportsPeakRules(list, saudiAirports, new DateTime(2026, 9, 18), new DateTime(2026, 9, 26), "2026 Suudi Arabistan Milli Günü (23 Eylül) Tatili Peak", 18.0);

            // 2027 Ramazan Umresi (24 Şubat - 14 Mart 2027) + Hac Sezonu (01 Mayıs - 30 Mayıs 2027) + Suudi Milli Günü
            AddAirportsPeakRules(list, saudiAirports, new DateTime(2027, 2, 24), new DateTime(2027, 3, 14), "2027 Ramazan Son 10 Gün (Kadir Gecesi) & Bayram Umresi Peak", 25.0);
            AddAirportsPeakRules(list, saudiAirports, new DateTime(2027, 5, 1), new DateTime(2027, 5, 30), "2027 Hac (Hajj) & Kurban Bayramı Kutsal Topraklar Peak", 28.0);
            AddAirportsPeakRules(list, saudiAirports, new DateTime(2027, 9, 18), new DateTime(2027, 9, 26), "2027 Suudi Arabistan Milli Günü (23 Eylül) Tatili Peak", 18.0);

            // 2028 Ramazan Umresi (13 Şubat - 02 Mart 2028) + Hac Sezonu (20 Nisan - 18 Mayıs 2028) + Suudi Milli Günü
            AddAirportsPeakRules(list, saudiAirports, new DateTime(2028, 2, 13), new DateTime(2028, 3, 2), "2028 Ramazan Son 10 Gün (Kadir Gecesi) & Bayram Umresi Peak", 25.0);
            AddAirportsPeakRules(list, saudiAirports, new DateTime(2028, 4, 20), new DateTime(2028, 5, 18), "2028 Hac (Hajj) & Kurban Bayramı Kutsal Topraklar Peak", 28.0);
            AddAirportsPeakRules(list, saudiAirports, new DateTime(2028, 9, 20), new DateTime(2028, 9, 26), "2028 Suudi Arabistan Milli Günü (23 Eylül) Tatili Peak", 18.0);

            // =================================================================
            // 8. KÖRFEZ, ORTA DOĞU & KUZEY AFRİKA (DXB, SHJ, KWI, BAH, BGW, EBL, ISU, BSR, AMM, BEY, CAI, ALY, SSH, HRG, ALG)
            // =================================================================
            string[] gulfAndRedSeaAirports = new string[] { "DXB", "SHJ", "KWI", "BAH", "SSH", "HRG", "CAI", "ALY" };
            // Kış Güneşi & Sömestr/Yılbaşı + BAE Milli Günü (2-3 Aralık) & Kuveyt Milli Günü (25-26 Şubat)
            AddAirportsPeakRules(list, gulfAndRedSeaAirports, new DateTime(2026, 1, 16), new DateTime(2026, 2, 8), "2026 Körfez & Kızıldeniz Kış Güneşi / Sömestr Peak", 18.0);
            AddAirportsPeakRules(list, gulfAndRedSeaAirports, new DateTime(2026, 11, 28), new DateTime(2026, 12, 6), "2026 BAE Milli Günü (Eid Al Etihad) & Kış Sezonu Peak", 18.0);
            AddAirportsPeakRules(list, gulfAndRedSeaAirports, new DateTime(2027, 1, 22), new DateTime(2027, 2, 14), "2027 Körfez & Kızıldeniz Kış Güneşi / Sömestr Peak", 18.0);
            AddAirportsPeakRules(list, gulfAndRedSeaAirports, new DateTime(2027, 11, 27), new DateTime(2027, 12, 5), "2027 BAE Milli Günü (Eid Al Etihad) & Kış Sezonu Peak", 18.0);
            AddAirportsPeakRules(list, gulfAndRedSeaAirports, new DateTime(2028, 1, 21), new DateTime(2028, 2, 13), "2028 Körfez & Kızıldeniz Kış Güneşi / Sömestr Peak", 18.0);
            AddAirportsPeakRules(list, gulfAndRedSeaAirports, new DateTime(2028, 11, 29), new DateTime(2028, 12, 5), "2028 BAE Milli Günü (Eid Al Etihad) & Kış Sezonu Peak", 18.0);

            list.Add(new RoutePeakDateRule { RouteOrAirport = "KWI", StartDate = new DateTime(2026, 2, 24), EndDate = new DateTime(2026, 3, 1), PeakName = "2026 Kuveyt Milli & Kurtuluş Günü (25-26 Şubat) Peak", PremiumPct = 20.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "KWI", StartDate = new DateTime(2027, 2, 24), EndDate = new DateTime(2027, 2, 28), PeakName = "2027 Kuveyt Milli & Kurtuluş Günü (25-26 Şubat) Peak", PremiumPct = 20.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "KWI", StartDate = new DateTime(2028, 2, 24), EndDate = new DateTime(2028, 2, 29), PeakName = "2028 Kuveyt Milli & Kurtuluş Günü (25-26 Şubat) Peak", PremiumPct = 20.0 });

            // =================================================================
            // 9. KIBRIS (ECN) & TÜRKİYE TURİZM / YAYLA HATLARI (AYT, BJV, DLM, TZX, RZV)
            // =================================================================
            string[] cyprusAndResortAirports = new string[] { "ECN", "AYT", "BJV", "DLM", "TZX", "RZV" };
            AddAirportsPeakRules(list, cyprusAndResortAirports, new DateTime(2026, 6, 19), new DateTime(2026, 9, 13), "2026 Kıbrıs & Akdeniz/Karadeniz Yüksek Yaz Sezonu Peak", 20.0);
            AddAirportsPeakRules(list, cyprusAndResortAirports, new DateTime(2027, 6, 18), new DateTime(2027, 9, 12), "2027 Kıbrıs & Akdeniz/Karadeniz Yüksek Yaz Sezonu Peak", 20.0);
            AddAirportsPeakRules(list, cyprusAndResortAirports, new DateTime(2028, 6, 16), new DateTime(2028, 9, 10), "2028 Kıbrıs & Akdeniz/Karadeniz Yüksek Yaz Sezonu Peak", 20.0);

            list.Add(new RoutePeakDateRule { RouteOrAirport = "ECN", StartDate = new DateTime(2026, 7, 17), EndDate = new DateTime(2026, 7, 22), PeakName = "2026 KKTC 20 Temmuz Barış ve Özgürlük Bayramı Peak", PremiumPct = 22.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "ECN", StartDate = new DateTime(2026, 11, 13), EndDate = new DateTime(2026, 11, 17), PeakName = "2026 KKTC 15 Kasım Cumhuriyet Bayramı Peak", PremiumPct = 20.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "ECN", StartDate = new DateTime(2027, 7, 16), EndDate = new DateTime(2027, 7, 21), PeakName = "2027 KKTC 20 Temmuz Barış ve Özgürlük Bayramı Peak", PremiumPct = 22.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "ECN", StartDate = new DateTime(2027, 11, 12), EndDate = new DateTime(2027, 11, 16), PeakName = "2027 KKTC 15 Kasım Cumhuriyet Bayramı Peak", PremiumPct = 20.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "ECN", StartDate = new DateTime(2028, 7, 19), EndDate = new DateTime(2028, 7, 24), PeakName = "2028 KKTC 20 Temmuz Barış ve Özgürlük Bayramı Peak", PremiumPct = 22.0 });
            list.Add(new RoutePeakDateRule { RouteOrAirport = "ECN", StartDate = new DateTime(2028, 11, 14), EndDate = new DateTime(2028, 11, 19), PeakName = "2028 KKTC 15 Kasım Cumhuriyet Bayramı Peak", PremiumPct = 20.0 });

            return list;
        }

        // =====================================================================
        // USD VERGİ TABLOSU VE TOPLAM ÜCRET -> NET (BASE+YR) AYRIŞTIRMA MOTORU
        // =====================================================================
        private const string RouteTaxesSchemaMarker = "V2_USER_164_ROUTES_USD";

        public static List<RouteTaxUsdEntry> LoadRouteTaxesUsd()
        {
            List<RouteTaxUsdEntry> list = new List<RouteTaxUsdEntry>();
            lock (_syncLock)
            {
                if (!File.Exists(RouteTaxesFilePath))
                {
                    list = GetDefaultRouteTaxesUsd();
                    SaveRouteTaxesUsd(list, false);
                    return list;
                }

                try
                {
                    string[] lines = File.ReadAllLines(RouteTaxesFilePath, Encoding.UTF8);
                    bool hasCurrentSchemaMarker = lines.Length > 0 &&
                        lines[0].IndexOf(RouteTaxesSchemaMarker, StringComparison.OrdinalIgnoreCase) >= 0;

                    if (!hasCurrentSchemaMarker)
                    {
                        list = GetDefaultRouteTaxesUsd();
                        SaveRouteTaxesUsd(list, false);
                        return list;
                    }

                    for (int i = 1; i < lines.Length; i++)
                    {
                        string line = lines[i];
                        if (string.IsNullOrWhiteSpace(line)) continue;
                        string[] p = line.Split('\t');
                        if (p.Length < 2) continue;

                        string code = NormalizeTaxKey(p[0]);
                        double tax = GroupFareWizardEngine.ParseFlexibleDouble(p[1]);
                        if (string.IsNullOrEmpty(code) || tax < 0) continue;

                        list.Add(new RouteTaxUsdEntry
                        {
                            RouteOrAirportCode = code,
                            TaxUsd = Math.Round(tax, 2),
                            Description = p.Length >= 3 ? p[2].Trim() : ""
                        });
                    }

                    if (list.Count == 0)
                    {
                        list = GetDefaultRouteTaxesUsd();
                        SaveRouteTaxesUsd(list, false);
                    }
                }
                catch
                {
                    list = GetDefaultRouteTaxesUsd();
                    SaveRouteTaxesUsd(list, false);
                }
            }
            return list;
        }

        public static void SaveRouteTaxesUsd(List<RouteTaxUsdEntry> entries, bool notifyShared = true)
        {
            lock (_syncLock)
            {
                _cachedTaxListRef = null;
                _cachedTaxDict = null;
                try
                {
                    StringBuilder sb = new StringBuilder();
                    sb.AppendLine("ROUTE_OR_AIRPORT\tTAX_USD\tDESCRIPTION\t" + RouteTaxesSchemaMarker);
                    if (entries != null)
                    {
                        foreach (RouteTaxUsdEntry e in entries)
                        {
                            if (e == null || string.IsNullOrWhiteSpace(e.RouteOrAirportCode)) continue;
                            sb.Append(CleanCell(NormalizeTaxKey(e.RouteOrAirportCode))).Append('\t')
                              .Append(e.TaxUsd.ToString("0.##", CultureInfo.InvariantCulture)).Append('\t')
                              .Append(CleanCell(e.Description)).AppendLine();
                        }
                    }
                    File.WriteAllText(RouteTaxesFilePath, sb.ToString(), Encoding.UTF8);
                }
                catch { }
            }
            if (notifyShared)
            {
            }
        }

        private static bool IsAsciiUpper(char c)
        {
            return c >= 'A' && c <= 'Z';
        }

        public static string NormalizeTaxKey(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return "";

            if (raw.Length == 7 && raw[3] == '-' &&
                IsAsciiUpper(raw[0]) && IsAsciiUpper(raw[1]) && IsAsciiUpper(raw[2]) &&
                IsAsciiUpper(raw[4]) && IsAsciiUpper(raw[5]) && IsAsciiUpper(raw[6]))
            {
                return raw;
            }
            if (raw.Length == 3 && IsAsciiUpper(raw[0]) && IsAsciiUpper(raw[1]) && IsAsciiUpper(raw[2]))
            {
                return raw;
            }
            if (raw.Length == 6 &&
                IsAsciiUpper(raw[0]) && IsAsciiUpper(raw[1]) && IsAsciiUpper(raw[2]) &&
                IsAsciiUpper(raw[3]) && IsAsciiUpper(raw[4]) && IsAsciiUpper(raw[5]))
            {
                return raw.Substring(0, 3) + "-" + raw.Substring(3, 3);
            }

            if (string.IsNullOrWhiteSpace(raw)) return "";
            string s = raw.Trim().ToUpperInvariant()
                .Replace("İ", "I").Replace("Ş", "S").Replace("Ğ", "G")
                .Replace("Ü", "U").Replace("Ö", "O").Replace("Ç", "C");

            if (s.Length == 3 && IsAsciiUpper(s[0]) && IsAsciiUpper(s[1]) && IsAsciiUpper(s[2]))
                return s;

            string normRoute = GroupFareWizardEngine.NormalizeMarketSemiRoute(s);
            if (normRoute.Length == 7 && normRoute[3] == '-')
                return normRoute;

            return s;
        }

        /// <summary>
        /// Excel veya CSV dosyasından USD cinsinden meydan/parkur vergilerini okur.
        /// </summary>
        public static List<RouteTaxUsdEntry> ParseTaxesFromFile(string filePath)
        {
            List<RouteTaxUsdEntry> result = new List<RouteTaxUsdEntry>();
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
                return result;

            string ext = (Path.GetExtension(filePath) ?? "").ToLowerInvariant();
            List<KeyValuePair<int, List<string>>> rows = ext == ".xlsx"
                ? SpreadsheetReader.ReadXlsxRows(filePath)
                : SpreadsheetReader.ReadCsvRows(filePath);

            return ExtractTaxesFromTabularRows(rows);
        }

        public static List<RouteTaxUsdEntry> ParseTaxesFromClipboardText(string rawText)
        {
            List<KeyValuePair<int, List<string>>> rows = new List<KeyValuePair<int, List<string>>>();
            if (string.IsNullOrWhiteSpace(rawText))
                return new List<RouteTaxUsdEntry>();

            string[] lines = rawText.Split(new string[] { "\r\n", "\n", "\r" }, StringSplitOptions.RemoveEmptyEntries);
            int idx = 0;
            foreach (string line in lines)
            {
                if (string.IsNullOrWhiteSpace(line)) continue;
                idx++;
                char sep = line.Contains("\t") ? '\t' : (line.Contains(";") ? ';' : ',');
                string[] parts = line.Split(sep);
                List<string> cells = new List<string>();
                foreach (string p in parts)
                    cells.Add((p ?? "").Trim().Trim('"'));
                rows.Add(new KeyValuePair<int, List<string>>(idx, cells));
            }
            return ExtractTaxesFromTabularRows(rows);
        }

        private static List<RouteTaxUsdEntry> ExtractTaxesFromTabularRows(List<KeyValuePair<int, List<string>>> rows)
        {
            List<RouteTaxUsdEntry> list = new List<RouteTaxUsdEntry>();
            if (rows == null || rows.Count == 0)
                return list;

            int colCode = 0, colTax = 1, colDesc = 2;
            int startRow = 0;

            for (int r = 0; r < Math.Min(rows.Count, 30); r++)
            {
                List<string> cells = rows[r].Value;
                if (cells == null || cells.Count < 2) continue;

                int cCode = -1, cTax = -1, cDesc = -1;
                for (int c = 0; c < cells.Count; c++)
                {
                    string h = (cells[c] ?? "").Trim().ToUpperInvariant();
                    if (h.Contains("PARKUR") || h.Contains("MEYDAN") || h.Contains("AIRPORT") || h.Contains("ROUTE") || h == "KOD" || h == "CODE" || h == "HAT" || h.Contains("SEMIROUTE"))
                        cCode = c;
                    else if (h.Contains("VERGI") || h.Contains("VERGİ") || h.Contains("TAX") || h.Contains("USD") || h.Contains("TUTAR"))
                        cTax = c;
                    else if (h.Contains("ACIKLAMA") || h.Contains("AÇIKLAMA") || h.Contains("DESC") || h.Contains("NOT"))
                        cDesc = c;
                }

                if (cCode >= 0 && cTax >= 0)
                {
                    colCode = cCode;
                    colTax = cTax;
                    colDesc = cDesc;
                    startRow = r + 1;
                    break;
                }
            }

            Dictionary<string, RouteTaxUsdEntry> dedup = new Dictionary<string, RouteTaxUsdEntry>(StringComparer.OrdinalIgnoreCase);
            for (int r = startRow; r < rows.Count; r++)
            {
                List<string> cells = rows[r].Value;
                if (cells == null || cells.Count < 2) continue;

                string rawCode = colCode < cells.Count ? (cells[colCode] ?? "").Trim() : "";
                string rawTax = colTax < cells.Count ? (cells[colTax] ?? "").Trim() : "";
                string rawDesc = (colDesc >= 0 && colDesc < cells.Count) ? (cells[colDesc] ?? "").Trim() : "";

                string normKey = NormalizeTaxKey(rawCode);
                if (string.IsNullOrEmpty(normKey)) continue;
                if (!Regex.IsMatch(normKey, @"^[A-Z]{3}(-[A-Z]{3})?$"))
                    continue;

                double taxVal = GroupFareWizardEngine.ParseFlexibleDouble(rawTax);
                if (taxVal <= 0) continue;

                dedup[normKey] = new RouteTaxUsdEntry
                {
                    RouteOrAirportCode = normKey,
                    TaxUsd = Math.Round(taxVal, 2),
                    Description = rawDesc
                };
            }

            return dedup.Values.ToList();
        }

        private static IList<RouteTaxUsdEntry> _cachedTaxListRef;
        private static int _cachedTaxListCount = -1;
        private static Dictionary<string, double> _cachedTaxDict;

        public static Dictionary<string, double> GetOrBuildTaxLookupDictionary(IList<RouteTaxUsdEntry> taxEntries)
        {
            if (taxEntries == null || taxEntries.Count == 0)
                return null;

            lock (_syncLock)
            {
                if ( object.ReferenceEquals(_cachedTaxListRef, taxEntries) &&
                     _cachedTaxListCount == taxEntries.Count &&
                     _cachedTaxDict != null)
                {
                    return _cachedTaxDict;
                }

                Dictionary<string, double> dict = new Dictionary<string, double>(taxEntries.Count * 2, StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < taxEntries.Count; i++)
                {
                    RouteTaxUsdEntry e = taxEntries[i];
                    if (e == null || string.IsNullOrEmpty(e.RouteOrAirportCode)) continue;
                    string k = NormalizeTaxKey(e.RouteOrAirportCode);
                    if (!string.IsNullOrEmpty(k))
                    {
                        dict[k] = Math.Max(0.0, e.TaxUsd);
                    }
                }

                _cachedTaxListRef = taxEntries;
                _cachedTaxListCount = taxEntries.Count;
                _cachedTaxDict = dict;
                return dict;
            }
        }

        public static void InvalidateTaxCache()
        {
            lock (_syncLock)
            {
                _cachedTaxListRef = null;
                _cachedTaxDict = null;
            }
        }

        /// <summary>
        /// Bir parkur (örn. "ESB-VKO" veya "CDG-ESB") için geçerli kişi başı USD vergiyi döndürür.
        /// Öncelik 1: Tam parkur eşleşmesi (örn. "ESB-VKO").
        /// Öncelik 2: Kalkış meydanı vergisi (örn. "ESB") + varsa Varış meydanı özel vergisi.
        /// </summary>
        public static double GetTaxUsdForRoute(string marketSemiRoute, IList<RouteTaxUsdEntry> taxEntries)
        {
            if (string.IsNullOrWhiteSpace(marketSemiRoute) || taxEntries == null || taxEntries.Count == 0)
                return 0.0;

            string normRoute = GroupFareWizardEngine.NormalizeMarketSemiRoute(marketSemiRoute);
            Dictionary<string, double> dict = GetOrBuildTaxLookupDictionary(taxEntries);
            if (dict != null)
            {
                double val;
                if (dict.TryGetValue(normRoute, out val))
                    return val;

                if (normRoute.Length == 7 && normRoute[3] == '-')
                {
                    string origFast = normRoute.Substring(0, 3);
                    if (dict.TryGetValue(origFast, out val))
                        return val;
                }
                else
                {
                    string orig, dest;
                    GroupFareWizardEngine.SplitSemiRoute(normRoute, out orig, out dest);
                    if (!string.IsNullOrEmpty(orig) && dict.TryGetValue(orig, out val))
                        return val;
                }
            }

            return 0.0;
        }

        private static RouteTaxUsdEntry CreateRouteTax(string compactRoute, double taxUsd, string note = "")
        {
            string norm = NormalizeTaxKey(compactRoute);
            string desc = string.IsNullOrEmpty(note)
                ? string.Format(CultureInfo.InvariantCulture, "{0} ({1}) Parkur Vergisi (USD)", compactRoute, norm)
                : string.Format(CultureInfo.InvariantCulture, "{0} ({1}) {2}", compactRoute, norm, note);
            return new RouteTaxUsdEntry
            {
                RouteOrAirportCode = norm,
                TaxUsd = Math.Round(taxUsd, 2),
                Description = desc
            };
        }

        public static List<RouteTaxUsdEntry> GetDefaultRouteTaxesUsd()
        {
            // Kullanıcının paylaştığı 164 parkurluk güncel USD vergi tablosu (eski meydan vergileri silindi; turuncu EUR satırları USD'ye çevrildi)
            return new List<RouteTaxUsdEntry>
            {
                // --- Görsel 1: Avrupa -> SAW (21 Parkur, USD) ---
                CreateRouteTax("AMSSAW", 91.1),
                CreateRouteTax("ARNSAW", 10.9),
                CreateRouteTax("BEGSAW", 27.8),
                CreateRouteTax("BERSAW", 37.1),
                CreateRouteTax("BGYSAW", 20.2),
                CreateRouteTax("BRUSAW", 45.1),
                CreateRouteTax("BSLSAW", 23.2),
                CreateRouteTax("BUDSAW", 42.3),
                CreateRouteTax("CDGSAW", 80.7),
                CreateRouteTax("CGNSAW", 30.1),
                CreateRouteTax("CPHSAW", 43.4),
                CreateRouteTax("DUSSAW", 51.1),
                CreateRouteTax("FCOSAW", 45.2),
                CreateRouteTax("FRASAW", 74.8),
                CreateRouteTax("HAJSAW", 45.8),
                CreateRouteTax("HAMSAW", 42.5),
                CreateRouteTax("LYSSAW", 50.5),
                CreateRouteTax("MUCSAW", 59.5),
                CreateRouteTax("PRGSAW", 32.7),
                CreateRouteTax("RTMSAW", 97.9),
                CreateRouteTax("STNSAW", 41.9),

                // --- Görsel 2: Avrupa -> SAW & Avrupa -> ESB (21 Parkur, USD) ---
                CreateRouteTax("STRSAW", 43.8),
                CreateRouteTax("VIESAW", 51.0),
                CreateRouteTax("TIASAW", 11.8),
                CreateRouteTax("ZRHSAW", 37.5),
                CreateRouteTax("SJJSAW", 16.9),
                CreateRouteTax("SKPSAW", 18.3),
                CreateRouteTax("PRNSAW", 18.0),
                CreateRouteTax("OTPESB", 25.4),
                CreateRouteTax("AMSESB", 92.6),
                CreateRouteTax("BCNESB", 24.7),
                CreateRouteTax("BEGESB", 27.8),
                CreateRouteTax("BERESB", 37.1),
                CreateRouteTax("CDGESB", 80.7),
                CreateRouteTax("CGNESB", 30.1),
                CreateRouteTax("DUSESB", 51.1),
                CreateRouteTax("FRAESB", 74.8),
                CreateRouteTax("GVAESB", 39.0),
                CreateRouteTax("MADESB", 29.1),
                CreateRouteTax("STNESB", 41.9),
                CreateRouteTax("STRESB", 43.8),
                CreateRouteTax("VIEESB", 51.0),

                // --- Görsel 3: Balkanlar -> ESB/ADB & SAW -> Avrupa (21 Parkur, USD) ---
                CreateRouteTax("TIAESB", 11.8),
                CreateRouteTax("SJJESB", 16.9),
                CreateRouteTax("SKPESB", 18.3),
                CreateRouteTax("BEGADB", 32.6),
                CreateRouteTax("SAWPRN", 20.2),
                CreateRouteTax("SAWSKP", 20.2),
                CreateRouteTax("SAWSJJ", 20.2),
                CreateRouteTax("SAWAMS", 20.2),
                CreateRouteTax("SAWARN", 20.2),
                CreateRouteTax("SAWBEG", 20.2),
                CreateRouteTax("SAWBER", 20.8),
                CreateRouteTax("SAWBGY", 20.2),
                CreateRouteTax("SAWBRU", 20.5),
                CreateRouteTax("SAWBSL", 20.2),
                CreateRouteTax("SAWBUD", 20.2),
                CreateRouteTax("SAWCDG", 20.2),
                CreateRouteTax("SAWCGN", 31.8),
                CreateRouteTax("SAWCPH", 20.2),
                CreateRouteTax("SAWDUS", 20.2),
                CreateRouteTax("SAWFCO", 20.2),
                CreateRouteTax("SAWFRA", 20.2),

                // --- Görsel 4 & 5: SAW / ESB / ADB -> Avrupa (29 Parkur, USD) ---
                CreateRouteTax("SAWHAJ", 28.9),
                CreateRouteTax("SAWHAM", 20.3),
                CreateRouteTax("SAWLYS", 20.2),
                CreateRouteTax("SAWMUC", 20.2),
                CreateRouteTax("SAWPRG", 20.2),
                CreateRouteTax("SAWSTN", 20.2),
                CreateRouteTax("SAWRTM", 20.2),
                CreateRouteTax("SAWSTR", 29.2),
                CreateRouteTax("SAWTIA", 20.2),
                CreateRouteTax("SAWVIE", 20.2),
                CreateRouteTax("SAWZRH", 20.2),
                CreateRouteTax("ESBAMS", 22.4),
                CreateRouteTax("ESBBCN", 22.4),
                CreateRouteTax("ESBBEG", 22.4),
                CreateRouteTax("ESBBER", 23.0),
                CreateRouteTax("ESBCDG", 22.4),
                CreateRouteTax("ESBCGN", 34.0),
                CreateRouteTax("ESBDUS", 22.4),
                CreateRouteTax("ESBFRA", 22.4),
                CreateRouteTax("ESBGVA", 22.4),
                CreateRouteTax("ESBMAD", 22.4),
                CreateRouteTax("ESBSTN", 22.4),
                CreateRouteTax("ESBSTR", 31.4),
                CreateRouteTax("ESBVIE", 22.4),
                CreateRouteTax("ESBTIA", 22.4),
                CreateRouteTax("ESBSJJ", 22.4),
                CreateRouteTax("ESBSKP", 22.4),
                CreateRouteTax("ESBOTP", 22.4),
                CreateRouteTax("ADBBEG", 20.2),

                // --- Görsel 6 Sol Sütun: BÖLGE ÇIKIŞ TAX (İlk 7 Turuncu Satır EUR -> USD Çevrildi + 29 USD Satır = 36 Parkur) ---
                CreateRouteTax("GYDSAW", 52.5, "Bölge Çıkış Vergisi (46 EUR ➔ USD)"),
                CreateRouteTax("GYDESB", 52.5, "Bölge Çıkış Vergisi (46 EUR ➔ USD)"),
                CreateRouteTax("TBSSAW", 32.5, "Bölge Çıkış Vergisi (28.53 EUR ➔ USD)"),
                CreateRouteTax("TBSESB", 32.5, "Bölge Çıkış Vergisi (28.53 EUR ➔ USD)"),
                CreateRouteTax("VKOSAW", 25.5, "Bölge Çıkış Vergisi (22.34 EUR ➔ USD)"),
                CreateRouteTax("VKOESB", 25.5, "Bölge Çıkış Vergisi (22.34 EUR ➔ USD)"),
                CreateRouteTax("LEDSAW", 26.0, "Bölge Çıkış Vergisi (22.74 EUR ➔ USD)"),
                CreateRouteTax("BSZSAW", 20.4),
                CreateRouteTax("BSZESB", 20.4),
                CreateRouteTax("TASESB", 29.0),
                CreateRouteTax("ALAESB", 35.4),
                CreateRouteTax("ALASAW", 35.4),
                CreateRouteTax("NQZESB", 15.7),
                CreateRouteTax("NQZSAW", 15.7),
                CreateRouteTax("ALGSAW", 12.7),
                CreateRouteTax("AMMESB", 82.2),
                CreateRouteTax("JEDSAW", 50.8),
                CreateRouteTax("JEDESB", 50.8),
                CreateRouteTax("MEDSAW", 29.3),
                CreateRouteTax("MEDESB", 29.3),
                CreateRouteTax("RUHSAW", 50.8),
                CreateRouteTax("DXBSAW", 36.8),
                CreateRouteTax("DXBESB", 36.8),
                CreateRouteTax("BEYESB", 35.8),
                CreateRouteTax("BEYSAW", 35.8),
                CreateRouteTax("CAISAW", 37.5),
                CreateRouteTax("CAIESB", 37.5),
                CreateRouteTax("HRGSAW", 37.5),
                CreateRouteTax("SSHSAW", 39.5),
                CreateRouteTax("ALYSAW", 37.5),
                CreateRouteTax("BGWSAW", 22.0),
                CreateRouteTax("EBLSAW", 32.0),
                CreateRouteTax("ISUSAW", 25.0),
                CreateRouteTax("DAMSAW", 21.5),
                CreateRouteTax("DAMESB", 21.5),
                CreateRouteTax("ALPSAW", 21.5),

                // --- Görsel 6 Sağ Sütun: TR ÇIKIŞ TAX (36 Parkur, USD) ---
                CreateRouteTax("SAWGYD", 31.4),
                CreateRouteTax("ESBGYD", 33.6),
                CreateRouteTax("SAWTBS", 20.2),
                CreateRouteTax("ESBTBS", 22.4),
                CreateRouteTax("SAWVKO", 35.5),
                CreateRouteTax("ESBVKO", 37.7),
                CreateRouteTax("SAWLED", 36.4),
                CreateRouteTax("SAWBSZ", 20.2),
                CreateRouteTax("ESBBSZ", 22.4),
                CreateRouteTax("ESBTAS", 26.4),
                CreateRouteTax("ESBALA", 23.4),
                CreateRouteTax("SAWALA", 21.2),
                CreateRouteTax("ESBNQZ", 23.4),
                CreateRouteTax("SAWNQZ", 21.2),
                CreateRouteTax("SAWALG", 20.2),
                CreateRouteTax("ESBAMM", 24.9),
                CreateRouteTax("SAWJED", 22.3),
                CreateRouteTax("ESBJED", 24.5),
                CreateRouteTax("SAWMED", 49.5),
                CreateRouteTax("ESBMED", 51.7),
                CreateRouteTax("SAWRUH", 22.3),
                CreateRouteTax("SAWDXB", 21.6),
                CreateRouteTax("ESBDXB", 23.8),
                CreateRouteTax("ESBBEY", 23.2),
                CreateRouteTax("SAWBEY", 21.0),
                CreateRouteTax("SAWCAI", 22.2),
                CreateRouteTax("ESBCAI", 24.4),
                CreateRouteTax("SAWHRG", 22.2),
                CreateRouteTax("SAWSSH", 22.2),
                CreateRouteTax("SAWALY", 22.2),
                CreateRouteTax("SAWBGW", 20.2),
                CreateRouteTax("SAWEBL", 20.2),
                CreateRouteTax("SAWISU", 20.2),
                CreateRouteTax("SAWDAM", 20.2),
                CreateRouteTax("ESBDAM", 22.4),
                CreateRouteTax("SAWALP", 20.2)
            };
        }

        private static string CleanCell(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Replace("\t", " ").Replace("\r", " ").Replace("\n", " ").Trim();
        }
    }
}
