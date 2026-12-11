using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;

namespace FareWizard
{
    public class ExcelPivotTemplate
    {
        public string TemplateName { get; set; }
        public string TargetDataset { get; set; } // "PAST" veya "FORWARD"
        public List<string> FilterSpecs { get; set; }
        public List<string> RowFields { get; set; }
        public List<string> ColumnFields { get; set; }
        public List<string> ValueFields { get; set; }
        public bool TabularAndRepeatLabels { get; set; }
        public bool DisableSubtotals { get; set; }
        public bool FilterToLoadedAgencyRoutes { get; set; }
        public bool FilterPastLastOneYear { get; set; }
        public bool FilterForwardToAgencyDatesAndMonths { get; set; }
        public bool FilterForwardStrictExactDaysOnly { get; set; }

        public ExcelPivotTemplate()
        {
            TemplateName = "Yeni Pivot Şablonu";
            TargetDataset = "PAST";
            FilterSpecs = new List<string>();
            RowFields = new List<string>();
            ColumnFields = new List<string>();
            ValueFields = new List<string>();
            TabularAndRepeatLabels = true;
            DisableSubtotals = true;
            FilterToLoadedAgencyRoutes = false;
            FilterPastLastOneYear = true;
            FilterForwardToAgencyDatesAndMonths = false;
            FilterForwardStrictExactDaysOnly = false;
        }

        public ExcelPivotTemplate Clone()
        {
            return new ExcelPivotTemplate
            {
                TemplateName = this.TemplateName,
                TargetDataset = this.TargetDataset,
                FilterSpecs = new List<string>(this.FilterSpecs ?? new List<string>()),
                RowFields = new List<string>(this.RowFields ?? new List<string>()),
                ColumnFields = new List<string>(this.ColumnFields ?? new List<string>()),
                ValueFields = new List<string>(this.ValueFields ?? new List<string>()),
                TabularAndRepeatLabels = this.TabularAndRepeatLabels,
                DisableSubtotals = this.DisableSubtotals,
                FilterToLoadedAgencyRoutes = this.FilterToLoadedAgencyRoutes,
                FilterPastLastOneYear = this.FilterPastLastOneYear,
                FilterForwardToAgencyDatesAndMonths = this.FilterForwardToAgencyDatesAndMonths,
                FilterForwardStrictExactDaysOnly = this.FilterForwardStrictExactDaysOnly
            };
        }
    }

    public class ExcelPivotTargetInfo
    {
        public string WorkbookName { get; set; }
        public string WorkbookFullPath { get; set; }
        public string SheetName { get; set; }
        public string PivotTableName { get; set; }
        public bool IsOlap { get; set; }
        public bool IsFromOpenExcel { get; set; }
        public bool IsFlatSheetOnly { get; set; }

        public string DisplayText
        {
            get
            {
                string srcBadge = IsFromOpenExcel ? "🟢 [Açık Excel]" : "📂 [Dosya]";
                if (IsFlatSheetOnly)
                {
                    return string.Format("{0} {1} ➔ {2} (Düz Tablo / Sayfa Verisi)", srcBadge, WorkbookName, SheetName);
                }
                string typeBadge = IsOlap ? "OLAP Küp / Veri Modeli" : "Standart Pivot";
                return string.Format("{0} {1} ➔ {2} ➔ {3} ({4})", srcBadge, WorkbookName, SheetName, PivotTableName, typeBadge);
            }
        }

        public override string ToString()
        {
            return DisplayText;
        }
    }

    public class ExcelPivotCapturedLayout
    {
        public List<string> FilterSpecs { get; set; }
        public List<string> RowFields { get; set; }
        public List<string> ColumnFields { get; set; }
        public List<string> ValueFields { get; set; }
        public List<string> AllAvailableFields { get; set; }

        public ExcelPivotCapturedLayout()
        {
            FilterSpecs = new List<string>();
            RowFields = new List<string>();
            ColumnFields = new List<string>();
            ValueFields = new List<string>();
            AllAvailableFields = new List<string>();
        }
    }

    /// <summary>
    /// Excel'deki mevcut bir PivotTable'ı (Standart veya OLAP Küp / PowerPivot Veri Modeli)
    /// kullanıcının belirlediği Filtre, Satır, Sütun ve Değer (Values) şablonuna göre
    /// otomatik düzenleyen ve veriyi doğrudan Grup Ücreti Çalışma Sihirbazı'na (Geçmiş / İleri Veri)
    /// aktaran otomasyon motoru.
    /// </summary>
    public static partial class ExcelPivotAutomator
    {
        // Excel XlPivotFieldOrientation sabitleri
        private const int xlHidden = 0;
        private const int xlRowField = 1;
        private const int xlColumnField = 2;
        private const int xlPageField = 3;
        private const int xlDataField = 4;

        // Excel XlConsolidationFunction sabitleri
        private const int xlSum = -4157;
        private const int xlAverage = -4106;
        private const int xlCount = -4112;

        // Excel XlLayoutRowType & XlPivotFieldRepeatLabels sabitleri
        private const int xlTabularRow = 1;
        private const int xlRepeatLabels = 2;

        // Win32 AccessibleObjectFromWindow (ROT'a henüz düşmemiş açık Excel pencerelerini yakalamak için)
        private const uint OBJID_NATIVEOM = 0xFFFFFFF0;
        private static readonly Guid IID_IDispatch = new Guid("{00020400-0000-0000-C000-000000000046}");

        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool EnumChildWindows(IntPtr hWndParent, EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

        [DllImport("oleacc.dll")]
        private static extern int AccessibleObjectFromWindow(IntPtr hwnd, uint dwId, ref Guid riid, [MarshalAs(UnmanagedType.IDispatch)] out object ppvObject);

        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        public static string TemplatesFilePath
        {
            get { return Path.Combine(GroupFareWizardEngine.GetDataDirectory(), "wizard_pivot_templates.json"); }
        }

        // =====================================================================
        // 1. PİVOT ŞABLONLARI YÖNETİMİ (VARSAYILAN ŞABLONLAR + JSON KAYIT/OKUMA)
        // =====================================================================
        public static List<ExcelPivotTemplate> GetDefaultTemplates()
        {
            return new List<ExcelPivotTemplate>
            {
                new ExcelPivotTemplate
                {
                    TemplateName = "[Geçmiş Veri] Standart AJet Geçmiş Uçuş Pivotu (Son 1 Yıl: 1 Sene Önce ➔ Bugün)",
                    TargetDataset = "PAST",
                    FilterSpecs = new List<string>(),
                    RowFields = new List<string>
                    {
                        "MARKET_SEMIROUTE / PARKUR / ROUTE",
                        "FLIGHT_YM / YM / AY",
                        "FLIGHT_YMD / YMD / FLIGHT_DATE / TARIH"
                    },
                    ColumnFields = new List<string>(),
                    ValueFields = new List<string>
                    {
                        "SUM:CAP / KAPASITE / CAPACITY",
                        "SUM:CYCLE / KONMA / SEFER SAYISI",
                        "SUM:PAX / SEAT_SOLD / YOLCU",
                        "AVG:LF / DF / DOLULUK",
                        "AVG:UNIT_REV / BIRIM GELIR / ORTALAMA UCRET"
                    },
                    TabularAndRepeatLabels = true,
                    DisableSubtotals = true,
                    FilterToLoadedAgencyRoutes = true,
                    FilterPastLastOneYear = true,
                    FilterForwardToAgencyDatesAndMonths = false,
                    FilterForwardStrictExactDaysOnly = false
                },
                new ExcelPivotTemplate
                {
                    TemplateName = "[Geçmiş Veri] Sadece Talepteki Parkurlar + Son 1 Yıl (1 Sene Önce ➔ Bugün)",
                    TargetDataset = "PAST",
                    FilterSpecs = new List<string>(),
                    RowFields = new List<string>
                    {
                        "MARKET_SEMIROUTE / PARKUR / ROUTE",
                        "FLIGHT_YM / YM / AY",
                        "FLIGHT_YMD / YMD / FLIGHT_DATE / TARIH"
                    },
                    ColumnFields = new List<string>(),
                    ValueFields = new List<string>
                    {
                        "SUM:CAP / KAPASITE / CAPACITY",
                        "SUM:CYCLE / KONMA / SEFER SAYISI",
                        "SUM:PAX / SEAT_SOLD / YOLCU",
                        "AVG:LF / DF / DOLULUK",
                        "AVG:UNIT_REV / BIRIM GELIR / ORTALAMA UCRET"
                    },
                    TabularAndRepeatLabels = true,
                    DisableSubtotals = true,
                    FilterToLoadedAgencyRoutes = true,
                    FilterPastLastOneYear = true,
                    FilterForwardToAgencyDatesAndMonths = false,
                    FilterForwardStrictExactDaysOnly = false
                },
                new ExcelPivotTemplate
                {
                    TemplateName = "[İleri Tarihli Veri] Standart İleri Tarih Uçuş Pivotu (Kapasite / Konma / DF)",
                    TargetDataset = "FORWARD",
                    FilterSpecs = new List<string>(),
                    RowFields = new List<string>
                    {
                        "Parkur / MARKET_SEMIROUTE / Hat",
                        "Ay / FLIGHT_YM / Yıl Ay",
                        "Tarih / FLIGHT_YMD / Uçuş Tarihi"
                    },
                    ColumnFields = new List<string>(),
                    ValueFields = new List<string>
                    {
                        "SUM:Kapasite / CAP / Arz Koltuk",
                        "SUM:Konma / CYCLE / Sefer Sayısı",
                        "SUM:Yolcu / PAX / SEAT_SOLD / Yolcu Sayısı",
                        "AVG:DF / LF / Doluluk Oranı",
                        "AVG:Birim Gelir / UNIT_REV / Ortalama Ücret"
                    },
                    TabularAndRepeatLabels = true,
                    DisableSubtotals = true,
                    FilterToLoadedAgencyRoutes = true,
                    FilterPastLastOneYear = false,
                    FilterForwardToAgencyDatesAndMonths = true,
                    FilterForwardStrictExactDaysOnly = false
                },
                new ExcelPivotTemplate
                {
                    TemplateName = "[İleri Tarihli Veri] Talep Excel'indeki Gün, Ay ve Parkurlar (Otomatik Filtreli)",
                    TargetDataset = "FORWARD",
                    FilterSpecs = new List<string>(),
                    RowFields = new List<string>
                    {
                        "Parkur / MARKET_SEMIROUTE / Hat",
                        "Ay / FLIGHT_YM / Yıl Ay",
                        "Tarih / FLIGHT_YMD / Uçuş Tarihi"
                    },
                    ColumnFields = new List<string>(),
                    ValueFields = new List<string>
                    {
                        "SUM:Kapasite / CAP / Arz Koltuk",
                        "SUM:Konma / CYCLE / Sefer Sayısı",
                        "SUM:Yolcu / PAX / SEAT_SOLD / Yolcu Sayısı",
                        "AVG:DF / LF / Doluluk Oranı",
                        "AVG:Birim Gelir / UNIT_REV / Ortalama Ücret"
                    },
                    TabularAndRepeatLabels = true,
                    DisableSubtotals = true,
                    FilterToLoadedAgencyRoutes = true,
                    FilterPastLastOneYear = false,
                    FilterForwardToAgencyDatesAndMonths = true,
                    FilterForwardStrictExactDaysOnly = false
                }
            };
        }

        public static List<ExcelPivotTemplate> LoadTemplates()
        {
            try
            {
                string path = TemplatesFilePath;
                if (File.Exists(path))
                {
                    string json = File.ReadAllText(path, Encoding.UTF8);
                    if (!string.IsNullOrWhiteSpace(json))
                    {
                        JavaScriptSerializer ser = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
                        List<ExcelPivotTemplate> loaded = ser.Deserialize<List<ExcelPivotTemplate>>(json);
                        if (loaded != null && loaded.Count > 0)
                        {
                            foreach (ExcelPivotTemplate t in loaded)
                            {
                                if (t.FilterSpecs == null) t.FilterSpecs = new List<string>();
                                if (t.RowFields == null) t.RowFields = new List<string>();
                                if (t.ColumnFields == null) t.ColumnFields = new List<string>();
                                if (t.ValueFields == null) t.ValueFields = new List<string>();
                                if (string.IsNullOrWhiteSpace(t.TargetDataset)) t.TargetDataset = "PAST";
                                for (int vIdx = 0; vIdx < t.ValueFields.Count; vIdx++)
                                {
                                    string vf = t.ValueFields[vIdx] ?? "";
                                    if (vf.IndexOf("PAX", StringComparison.OrdinalIgnoreCase) >= 0 &&
                                        vf.IndexOf("SEAT_SOLD", StringComparison.OrdinalIgnoreCase) < 0)
                                    {
                                        t.ValueFields[vIdx] = vf + " / SEAT_SOLD";
                                    }
                                }
                            }
                            return loaded;
                        }
                    }
                }
            }
            catch { }

            List<ExcelPivotTemplate> defaults = GetDefaultTemplates();
            SaveTemplates(defaults, false);
            return defaults;
        }

        public static void SaveTemplates(List<ExcelPivotTemplate> templates, bool notifyShared = true)
        {
            try
            {
                if (templates == null)
                    templates = GetDefaultTemplates();
                JavaScriptSerializer ser = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
                string json = ser.Serialize(templates);
                File.WriteAllText(TemplatesFilePath, json, Encoding.UTF8);
                if (notifyShared)
                {
                }
            }
            catch { }
        }

        // =====================================================================
        // 2. GEÇ BAĞLAMALI (LATE-BOUND) EXCEL COM YARDIMCILARI
        // =====================================================================
        private static readonly CultureInfo ExcelComCultureEnUs = new CultureInfo(1033);

        private static object InvokeExcelComMember(object target, string memberName, BindingFlags flags, object[] args)
        {
            if (target == null) return null;
            Type t = target.GetType();
            try
            {
                return t.InvokeMember(memberName, flags, null, target, args, ExcelComCultureEnUs);
            }
            catch (TargetInvocationException tie)
            {
                COMException comEx = tie.InnerException as COMException;
                if (comEx != null && (uint)comEx.ErrorCode == 0x80028018)
                {
                    try
                    {
                        return t.InvokeMember(memberName, flags, null, target, args, CultureInfo.CurrentCulture);
                    }
                    catch
                    {
                        return t.InvokeMember(memberName, flags, null, target, args, CultureInfo.InvariantCulture);
                    }
                }
                throw;
            }
        }

        private static object ComGet(object target, string propName, params object[] args)
        {
            if (target == null) return null;
            try
            {
                return InvokeExcelComMember(
                    target,
                    propName,
                    BindingFlags.GetProperty | BindingFlags.Public | BindingFlags.Instance,
                    args);
            }
            catch
            {
                return InvokeExcelComMember(
                    target,
                    propName,
                    BindingFlags.InvokeMethod | BindingFlags.GetProperty | BindingFlags.Public | BindingFlags.Instance,
                    args);
            }
        }

        private static void ComSet(object target, string propName, object value)
        {
            if (target == null) return;
            InvokeExcelComMember(
                target,
                propName,
                BindingFlags.SetProperty | BindingFlags.Public | BindingFlags.Instance,
                new object[] { value });
        }

        private static object ComCall(object target, string methodName, params object[] args)
        {
            if (target == null) return null;
            return InvokeExcelComMember(
                target,
                methodName,
                BindingFlags.InvokeMethod | BindingFlags.GetProperty | BindingFlags.Public | BindingFlags.Instance,
                args);
        }

        private static string SafeComString(object target, string propName)
        {
            try
            {
                object v = ComGet(target, propName);
                return v != null ? Convert.ToString(v, CultureInfo.InvariantCulture).Trim() : "";
            }
            catch
            {
                return "";
            }
        }

        private static int SafeComInt(object target, string propName, int fallback = 0)
        {
            try
            {
                object v = ComGet(target, propName);
                if (v == null) return fallback;
                return Convert.ToInt32(v, CultureInfo.InvariantCulture);
            }
            catch
            {
                return fallback;
            }
        }

        private static bool SafeComBool(object target, string propName, bool fallback = false)
        {
            try
            {
                object v = ComGet(target, propName);
                if (v == null) return fallback;
                return Convert.ToBoolean(v, CultureInfo.InvariantCulture);
            }
            catch
            {
                return fallback;
            }
        }

        /// <summary>
        /// Bilgisayarda açık olan tüm Excel.Application örneklerini hem ROT (GetActiveObject)
        /// hem de Win32 AccessibleObjectFromWindow (EXCEL7) üzerinden eksiksiz bulur.
        /// </summary>
        private static List<object> GetRunningExcelApplications()
        {
            List<object> apps = new List<object>();
            HashSet<int> seenHwnds = new HashSet<int>();

            try
            {
                object rotApp = Marshal.GetActiveObject("Excel.Application");
                if (rotApp != null)
                {
                    int hwnd = SafeComInt(rotApp, "Hwnd", 0);
                    if (hwnd != 0) seenHwnds.Add(hwnd);
                    apps.Add(rotApp);
                }
            }
            catch { }

            try
            {
                EnumWindows((hWndTop, lParam) =>
                {
                    StringBuilder sbClass = new StringBuilder(64);
                    GetClassName(hWndTop, sbClass, sbClass.Capacity);
                    if (string.Equals(sbClass.ToString(), "XLMAIN", StringComparison.OrdinalIgnoreCase))
                    {
                        EnumChildWindows(hWndTop, (hWndChild, lParam2) =>
                        {
                            StringBuilder sbChild = new StringBuilder(64);
                            GetClassName(hWndChild, sbChild, sbChild.Capacity);
                            if (string.Equals(sbChild.ToString(), "EXCEL7", StringComparison.OrdinalIgnoreCase))
                            {
                                object nativeWin = null;
                                Guid iid = IID_IDispatch;
                                int hr = AccessibleObjectFromWindow(hWndChild, OBJID_NATIVEOM, ref iid, out nativeWin);
                                if (hr >= 0 && nativeWin != null)
                                {
                                    try
                                    {
                                        object app = ComGet(nativeWin, "Application");
                                        if (app != null)
                                        {
                                            int appHwnd = SafeComInt(app, "Hwnd", hWndTop.ToInt32());
                                            if (!seenHwnds.Contains(appHwnd))
                                            {
                                                seenHwnds.Add(appHwnd);
                                                apps.Add(app);
                                            }
                                        }
                                    }
                                    catch { }
                                }
                                return false;
                            }
                            return true;
                        }, IntPtr.Zero);
                    }
                    return true;
                }, IntPtr.Zero);
            }
            catch { }

            return apps;
        }

        // =====================================================================
        // 3. AÇIK EXCEL VEYA DOSYADAKİ PİVOT TABLOLARI KEŞFETME
        // =====================================================================
        public static List<ExcelPivotTargetInfo> DiscoverOpenExcelTargets()
        {
            List<ExcelPivotTargetInfo> results = new List<ExcelPivotTargetInfo>();
            List<object> apps = GetRunningExcelApplications();

            foreach (object app in apps)
            {
                try
                {
                    object workbooks = ComGet(app, "Workbooks");
                    int wbCount = SafeComInt(workbooks, "Count", 0);
                    for (int w = 1; w <= wbCount; w++)
                    {
                        object wb = null;
                        try { wb = ComGet(workbooks, "Item", w); } catch { }
                        if (wb == null) continue;

                        string wbName = SafeComString(wb, "Name");
                        string wbFull = SafeComString(wb, "FullName");
                        InspectWorkbookTargets(wb, wbName, wbFull, true, results);
                    }
                }
                catch { }
            }

            // Önce gerçek PivotTable olanları, sonra düz sayfaları sırala
            return results
                .OrderBy(x => x.IsFlatSheetOnly ? 1 : 0)
                .ThenBy(x => x.WorkbookName, StringComparer.OrdinalIgnoreCase)
                .ThenBy(x => x.SheetName, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        public static List<ExcelPivotTargetInfo> DiscoverFileTargets(string filePath)
        {
            List<ExcelPivotTargetInfo> results = new List<ExcelPivotTargetInfo>();
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
                return results;

            string fullPath = Path.GetFullPath(filePath);
            string fileName = Path.GetFileName(fullPath);

            // Önce bu dosya zaten açık bir Excel'de var mı kontrol et
            List<object> openApps = GetRunningExcelApplications();
            foreach (object app in openApps)
            {
                try
                {
                    object workbooks = ComGet(app, "Workbooks");
                    int wbCount = SafeComInt(workbooks, "Count", 0);
                    for (int w = 1; w <= wbCount; w++)
                    {
                        object wb = ComGet(workbooks, "Item", w);
                        string wbFull = SafeComString(wb, "FullName");
                        string wbName = SafeComString(wb, "Name");
                        if (string.Equals(wbFull, fullPath, StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(wbName, fileName, StringComparison.OrdinalIgnoreCase))
                        {
                            InspectWorkbookTargets(wb, wbName, wbFull, true, results);
                            if (results.Count > 0)
                                return results.OrderBy(x => x.IsFlatSheetOnly ? 1 : 0).ToList();
                        }
                    }
                }
                catch { }
            }

            // Açık değilse Excel COM ile arka planda açıp içindeki PivotTable'ları tara
            object tempApp = null;
            object tempWb = null;
            try
            {
                Type excelType = Type.GetTypeFromProgID("Excel.Application");
                if (excelType != null)
                {
                    tempApp = Activator.CreateInstance(excelType);
                    try { ComSet(tempApp, "Visible", false); } catch { }
                    try { ComSet(tempApp, "DisplayAlerts", false); } catch { }
                    object workbooks = ComGet(tempApp, "Workbooks");
                    // ReadOnly = true, UpdateLinks = 0
                    tempWb = ComCall(workbooks, "Open", fullPath, 0, true);
                    if (tempWb != null)
                    {
                        InspectWorkbookTargets(tempWb, fileName, fullPath, false, results);
                    }
                }
            }
            catch { }
            finally
            {
                if (tempWb != null)
                {
                    try { ComCall(tempWb, "Close", false); } catch { }
                }
                if (tempApp != null)
                {
                    try { ComCall(tempApp, "Quit"); } catch { }
                }
            }

            if (results.Count == 0)
            {
                // Excel yüklü değilse bile düz dosya olarak ekle
                results.Add(new ExcelPivotTargetInfo
                {
                    WorkbookName = fileName,
                    WorkbookFullPath = fullPath,
                    SheetName = "Tüm Sayfalar",
                    PivotTableName = "",
                    IsOlap = false,
                    IsFromOpenExcel = false,
                    IsFlatSheetOnly = true
                });
            }

            return results.OrderBy(x => x.IsFlatSheetOnly ? 1 : 0).ToList();
        }

        private static void InspectWorkbookTargets(object wb, string wbName, string wbFull, bool isOpenExcel, List<ExcelPivotTargetInfo> results)
        {
            object sheets = ComGet(wb, "Worksheets");
            int shCount = SafeComInt(sheets, "Count", 0);
            for (int s = 1; s <= shCount; s++)
            {
                object ws = null;
                try { ws = ComGet(sheets, "Item", s); } catch { }
                if (ws == null) continue;

                string shName = SafeComString(ws, "Name");
                int ptFoundOnSheet = 0;

                try
                {
                    object pivotTables = ComCall(ws, "PivotTables");
                    int ptCount = SafeComInt(pivotTables, "Count", 0);
                    for (int p = 1; p <= ptCount; p++)
                    {
                        object pt = ComCall(pivotTables, "Item", p);
                        if (pt == null) continue;

                        string ptName = SafeComString(pt, "Name");
                        bool isOlap = false;
                        try
                        {
                            object pc = ComCall(pt, "PivotCache");
                            if (pc != null)
                                isOlap = SafeComBool(pc, "OLAP", false);
                        }
                        catch { }

                        results.Add(new ExcelPivotTargetInfo
                        {
                            WorkbookName = wbName,
                            WorkbookFullPath = wbFull,
                            SheetName = shName,
                            PivotTableName = ptName,
                            IsOlap = isOlap,
                            IsFromOpenExcel = isOpenExcel,
                            IsFlatSheetOnly = false
                        });
                        ptFoundOnSheet++;
                    }
                }
                catch { }

                if (ptFoundOnSheet == 0)
                {
                    results.Add(new ExcelPivotTargetInfo
                    {
                        WorkbookName = wbName,
                        WorkbookFullPath = wbFull,
                        SheetName = shName,
                        PivotTableName = "",
                        IsOlap = false,
                        IsFromOpenExcel = isOpenExcel,
                        IsFlatSheetOnly = true
                    });
                }
            }
        }

        // =====================================================================
        // 4. MEVCUT PİVOT DÜZENİNİ VE TÜM ALAN LİSTESİNİ EXCEL'DEN YAKALAMA
        // =====================================================================
        public static ExcelPivotCapturedLayout CaptureLayoutAndFields(ExcelPivotTargetInfo target, out string statusMessage)
        {
            ExcelPivotCapturedLayout captured = new ExcelPivotCapturedLayout();
            statusMessage = "";

            if (target == null)
            {
                statusMessage = "Lütfen önce listeden bir Excel Pivot Tablosu seçin.";
                return captured;
            }

            object app = null;
            object wb = null;
            object ws = null;
            object pt = null;
            bool openedTempApp = false;

            try
            {
                if (!ResolveTargetComObjects(target, true, out app, out wb, out ws, out pt, out openedTempApp, out statusMessage))
                {
                    return captured;
                }

                if (target.IsFlatSheetOnly || pt == null)
                {
                    // Düz tablo ise ilk satırlardaki sütun başlıklarını alan listesi olarak çıkar
                    List<KeyValuePair<int, List<string>>> rows = ReadWorksheetRangeRows(ws, null);
                    HashSet<string> seenHeaders = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    int scan = Math.Min(rows.Count, 30);
                    for (int r = 0; r < scan; r++)
                    {
                        foreach (string cell in rows[r].Value)
                        {
                            string c = (cell ?? "").Trim();
                            if (!string.IsNullOrWhiteSpace(c) && c.Length <= 60 && !Regex.IsMatch(c, @"^\d+([.,]\d+)?$"))
                            {
                                if (seenHeaders.Add(c))
                                    captured.AllAvailableFields.Add(c);
                            }
                        }
                        if (captured.AllAvailableFields.Count >= 4)
                            break;
                    }
                    statusMessage = string.Format("'{0}' sayfasından {1} sütun başlığı okundu.", target.SheetName, captured.AllAvailableFields.Count);
                    return captured;
                }

                bool isOlap = false;
                try
                {
                    object pc = ComCall(pt, "PivotCache");
                    if (pc != null) isOlap = SafeComBool(pc, "OLAP", false);
                }
                catch { }

                if (isOlap)
                {
                    CaptureOlapPivotLayout(pt, captured);
                }
                else
                {
                    CaptureStandardPivotLayout(pt, captured);
                }

                statusMessage = string.Format(
                    "'{0}' üzerinden mevcut düzen yakalandı: {1} Filtre, {2} Satır, {3} Sütun, {4} Değer alanı ({5} toplam kullanılabilir alan).",
                    target.PivotTableName,
                    captured.FilterSpecs.Count,
                    captured.RowFields.Count,
                    captured.ColumnFields.Count,
                    captured.ValueFields.Count,
                    captured.AllAvailableFields.Count);
            }
            catch (Exception ex)
            {
                statusMessage = "Pivot düzeni okunurken hata: " + ex.Message;
            }
            finally
            {
                if (openedTempApp)
                {
                    if (wb != null) { try { ComCall(wb, "Close", false); } catch { } }
                    if (app != null) { try { ComCall(app, "Quit"); } catch { } }
                }
            }

            return captured;
        }

        private static void CaptureStandardPivotLayout(object pt, ExcelPivotCapturedLayout captured)
        {
            // 1. Filtreler (PageFields)
            ReadFieldCollectionNames(ComGet(pt, "PageFields"), captured.FilterSpecs, true);

            // 2. Satırlar (RowFields)
            ReadFieldCollectionNames(ComGet(pt, "RowFields"), captured.RowFields, false);

            // 3. Sütunlar (ColumnFields)
            ReadFieldCollectionNames(ComGet(pt, "ColumnFields"), captured.ColumnFields, false);

            // 4. Değerler (DataFields)
            try
            {
                object dataFields = ComGet(pt, "DataFields");
                int dfCount = SafeComInt(dataFields, "Count", 0);
                for (int i = 1; i <= dfCount; i++)
                {
                    object df = ComCall(dataFields, "Item", i);
                    if (df == null) continue;
                    string srcName = SafeComString(df, "SourceName");
                    string name = SafeComString(df, "Name");
                    string caption = SafeComString(df, "Caption");
                    int func = SafeComInt(df, "Function", xlSum);
                    string prefix = func == xlAverage ? "AVG:" : (func == xlCount ? "COUNT:" : "SUM:");
                    string bestName = !string.IsNullOrWhiteSpace(srcName) ? srcName : (!string.IsNullOrWhiteSpace(name) ? name : caption);
                    if (!string.IsNullOrWhiteSpace(bestName))
                        captured.ValueFields.Add(prefix + bestName);
                }
            }
            catch { }

            // 5. Tüm PivotFields listesi
            try
            {
                object allFields = ComCall(pt, "PivotFields");
                int count = SafeComInt(allFields, "Count", 0);
                HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                for (int i = 1; i <= count; i++)
                {
                    object pf = ComCall(allFields, "Item", i);
                    if (pf == null) continue;
                    string name = SafeComString(pf, "Name");
                    if (string.IsNullOrWhiteSpace(name) || IsSyntheticValuesFieldName(name))
                        continue;
                    if (seen.Add(name))
                        captured.AllAvailableFields.Add(name);
                }
            }
            catch { }
        }

        private static void CaptureOlapPivotLayout(object pt, ExcelPivotCapturedLayout captured)
        {
            List<KeyValuePair<int, string>> pageList = new List<KeyValuePair<int, string>>();
            List<KeyValuePair<int, string>> rowList = new List<KeyValuePair<int, string>>();
            List<KeyValuePair<int, string>> colList = new List<KeyValuePair<int, string>>();
            List<KeyValuePair<int, string>> valList = new List<KeyValuePair<int, string>>();
            HashSet<string> seenAll = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            try
            {
                object cubeFields = ComGet(pt, "CubeFields");
                int count = SafeComInt(cubeFields, "Count", 0);
                for (int i = 1; i <= count; i++)
                {
                    object cf = ComCall(cubeFields, "Item", i);
                    if (cf == null) continue;

                    string name = SafeComString(cf, "Name");
                    string caption = SafeComString(cf, "Caption");
                    string display = !string.IsNullOrWhiteSpace(caption) ? caption : name;
                    if (string.IsNullOrWhiteSpace(display) || IsSyntheticValuesFieldName(display))
                        continue;

                    if (seenAll.Add(display))
                        captured.AllAvailableFields.Add(display);

                    int orient = SafeComInt(cf, "Orientation", xlHidden);
                    int pos = SafeComInt(cf, "Position", i);
                    if (orient == xlPageField)
                    {
                        string curPage = "";
                        try { curPage = SafeComString(cf, "CurrentPageName"); } catch { }
                        string spec = display;
                        if (!string.IsNullOrWhiteSpace(curPage) && !curPage.EndsWith(".[All]", StringComparison.OrdinalIgnoreCase))
                            spec = display + "=" + ExtractLeafToken(curPage);
                        pageList.Add(new KeyValuePair<int, string>(pos, spec));
                    }
                    else if (orient == xlRowField)
                    {
                        rowList.Add(new KeyValuePair<int, string>(pos, display));
                    }
                    else if (orient == xlColumnField)
                    {
                        colList.Add(new KeyValuePair<int, string>(pos, display));
                    }
                    else if (orient == xlDataField)
                    {
                        valList.Add(new KeyValuePair<int, string>(pos, display));
                    }
                }
            }
            catch { }

            captured.FilterSpecs.AddRange(pageList.OrderBy(x => x.Key).Select(x => x.Value));
            captured.RowFields.AddRange(rowList.OrderBy(x => x.Key).Select(x => x.Value));
            captured.ColumnFields.AddRange(colList.OrderBy(x => x.Key).Select(x => x.Value));
            captured.ValueFields.AddRange(valList.OrderBy(x => x.Key).Select(x => x.Value));
        }

        private static void ReadFieldCollectionNames(object fieldsCol, List<string> targetList, bool includeCurrentPage)
        {
            if (fieldsCol == null) return;
            try
            {
                int count = SafeComInt(fieldsCol, "Count", 0);
                List<KeyValuePair<int, string>> ordered = new List<KeyValuePair<int, string>>();
                for (int i = 1; i <= count; i++)
                {
                    object pf = ComCall(fieldsCol, "Item", i);
                    if (pf == null) continue;
                    string srcName = SafeComString(pf, "SourceName");
                    string name = SafeComString(pf, "Name");
                    string best = !string.IsNullOrWhiteSpace(srcName) ? srcName : name;
                    if (string.IsNullOrWhiteSpace(best) || IsSyntheticValuesFieldName(best))
                        continue;

                    if (includeCurrentPage)
                    {
                        try
                        {
                            object cp = ComGet(pf, "CurrentPage");
                            string cpName = cp != null ? SafeComString(cp, "Name") : "";
                            if (string.IsNullOrWhiteSpace(cpName) && cp != null)
                                cpName = Convert.ToString(cp, CultureInfo.InvariantCulture);
                            if (!string.IsNullOrWhiteSpace(cpName) &&
                                !string.Equals(cpName, "(All)", StringComparison.OrdinalIgnoreCase) &&
                                !string.Equals(cpName, "(Tümü)", StringComparison.OrdinalIgnoreCase))
                            {
                                best = best + "=" + cpName;
                            }
                        }
                        catch { }
                    }

                    int pos = SafeComInt(pf, "Position", i);
                    ordered.Add(new KeyValuePair<int, string>(pos, best));
                }
                targetList.AddRange(ordered.OrderBy(x => x.Key).Select(x => x.Value));
            }
            catch { }
        }

        private static bool IsSyntheticValuesFieldName(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return true;
            string n = name.Trim().ToUpperInvariant();
            return n == "DATA" || n == "VALUES" || n == "DEĞERLER" || n == "DEGERLER" || n == "[MEASURES]";
        }

        // =====================================================================
        // 5. ŞABLONU EXCEL PİVOT TABLOSUNA UYGULAMA VE VERİYİ ÇEKME
        // =====================================================================
        public static void ExtractAgencyRequestDatesAndMonths(
            IEnumerable<AgencyFareRequestInput> agencyRequests,
            out List<DateTime> distinctDates,
            out List<string> distinctYms,
            out HashSet<int> yearMonthKeys)
        {
            distinctDates = new List<DateTime>();
            distinctYms = new List<string>();
            yearMonthKeys = new HashSet<int>();

            if (agencyRequests == null)
                return;

            HashSet<DateTime> seenDates = new HashSet<DateTime>();
            HashSet<string> seenYms = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (AgencyFareRequestInput req in agencyRequests)
            {
                if (req == null) continue;

                DateTime? dt = req.ParsedFlightDate;
                if (!dt.HasValue && !string.IsNullOrWhiteSpace(req.FlightDateText))
                {
                    DateTime parsedDt;
                    if (GroupFareWizardEngine.TryParseFlexibleDate(req.FlightDateText, out parsedDt))
                        dt = parsedDt;
                }

                if (dt.HasValue)
                {
                    DateTime dOnly = dt.Value.Date;
                    if (seenDates.Add(dOnly))
                        distinctDates.Add(dOnly);

                    int ymKey = dOnly.Year * 100 + dOnly.Month;
                    yearMonthKeys.Add(ymKey);
                    string ymStr = string.Format(CultureInfo.InvariantCulture, "{0:D4}-{1:D2}", dOnly.Year, dOnly.Month);
                    if (seenYms.Add(ymStr))
                        distinctYms.Add(ymStr);
                }

                if (!string.IsNullOrWhiteSpace(req.FlightYm))
                {
                    int y, m;
                    string normYm = GroupFareWizardEngine.NormalizeFlightYm(req.FlightYm, dt, out y, out m);
                    if (y >= 2000 && m >= 1 && m <= 12)
                    {
                        yearMonthKeys.Add(y * 100 + m);
                        if (!string.IsNullOrWhiteSpace(normYm) && seenYms.Add(normYm))
                            distinctYms.Add(normYm);
                    }
                }
            }

            distinctDates.Sort();
            distinctYms.Sort(StringComparer.OrdinalIgnoreCase);
        }

        public static List<CompanyFlightMetricRow> FilterCompanyMetricsByDateRules(
            List<CompanyFlightMetricRow> rows,
            ExcelPivotTemplate template,
            IEnumerable<AgencyFareRequestInput> agencyRequests,
            DateTime? referenceToday = null)
        {
            if (rows == null || rows.Count == 0 || template == null)
                return rows ?? new List<CompanyFlightMetricRow>();

            bool isForward = string.Equals(template.TargetDataset, "FORWARD", StringComparison.OrdinalIgnoreCase);

            // 1. Geçmiş Veri: Tam 1 Sene Önceki Tarihten Bugüne Kadar Filtrele
            if (!isForward && template.FilterPastLastOneYear)
            {
                DateTime endDate = (referenceToday ?? DateTime.Today).Date;
                DateTime startDate = endDate.AddYears(-1).Date;
                int startYmKey = startDate.Year * 100 + startDate.Month;
                int endYmKey = endDate.Year * 100 + endDate.Month;

                List<CompanyFlightMetricRow> filteredPast = rows.Where(x =>
                {
                    if (x == null) return false;
                    if (x.ParsedDate.HasValue)
                    {
                        DateTime d = x.ParsedDate.Value.Date;
                        return d >= startDate && d <= endDate;
                    }
                    if (x.Year >= 2000 && x.Month >= 1 && x.Month <= 12)
                    {
                        int ym = x.Year * 100 + x.Month;
                        return ym >= startYmKey && ym <= endYmKey;
                    }
                    return true;
                }).ToList();

                // Eğer kaynak veride bu 1 yıllık pencerede kayıt varsa filtreli listeyi döndür
                if (filteredPast.Count > 0)
                    rows = filteredPast;
            }

            // 2. İleri Tarihli Veri: Talep Excel'indeki Gün ve Aylara Göre Filtrele
            if (isForward && template.FilterForwardToAgencyDatesAndMonths && agencyRequests != null)
            {
                List<DateTime> reqDates;
                List<string> reqYms;
                HashSet<int> reqYmKeys;
                ExtractAgencyRequestDatesAndMonths(agencyRequests, out reqDates, out reqYms, out reqYmKeys);

                if (reqDates.Count > 0 || reqYmKeys.Count > 0)
                {
                    HashSet<DateTime> reqDateSet = new HashSet<DateTime>(reqDates);
                    List<CompanyFlightMetricRow> filteredFw = rows.Where(x =>
                    {
                        if (x == null) return false;
                        if (template.FilterForwardStrictExactDaysOnly && reqDateSet.Count > 0)
                        {
                            if (x.ParsedDate.HasValue)
                                return reqDateSet.Contains(x.ParsedDate.Value.Date);
                            if (x.Year >= 2000 && x.Month >= 1 && x.Month <= 12)
                                return reqYmKeys.Contains(x.Year * 100 + x.Month);
                            return false;
                        }
                        else
                        {
                            if (x.ParsedDate.HasValue)
                            {
                                DateTime d = x.ParsedDate.Value.Date;
                                return reqDateSet.Contains(d) || reqYmKeys.Contains(d.Year * 100 + d.Month);
                            }
                            if (x.Year >= 2000 && x.Month >= 1 && x.Month <= 12)
                                return reqYmKeys.Contains(x.Year * 100 + x.Month);
                            return false;
                        }
                    }).ToList();

                    if (filteredFw.Count > 0)
                        rows = filteredFw;
                }
            }

            return rows;
        }

        public static List<CompanyFlightMetricRow> ApplyTemplateAndParseMetrics(
            ExcelPivotTargetInfo target,
            ExcelPivotTemplate template,
            IEnumerable<string> agencyRoutes,
            int defaultCapacity,
            bool onlyConfigureInExcel,
            out string statusMessage,
            IEnumerable<AgencyFareRequestInput> agencyRequests = null)
        {
            List<KeyValuePair<int, List<string>>> extractedRows;
            bool ok = ApplyTemplateToExcelPivot(
                target,
                template,
                agencyRoutes,
                onlyConfigureInExcel,
                out extractedRows,
                out statusMessage,
                agencyRequests);

            if (!ok || onlyConfigureInExcel || extractedRows == null || extractedRows.Count == 0)
                return new List<CompanyFlightMetricRow>();

            string dsTag = (template != null && !string.IsNullOrWhiteSpace(template.TargetDataset))
                ? template.TargetDataset
                : "PAST";

            List<CompanyFlightMetricRow> parsed = GroupFareWizardEngine.ParseCompanyFlightRows(
                extractedRows,
                dsTag,
                defaultCapacity);

            // Eğer "Sadece Acente Talebindeki Parkurları Filtrele" seçiliyse ve aktif talep parkurları varsa
            if (template != null && template.FilterToLoadedAgencyRoutes && agencyRoutes != null)
            {
                HashSet<string> allowedRoutes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (string r in agencyRoutes)
                {
                    string nr = GroupFareWizardEngine.NormalizeMarketSemiRoute(r ?? "");
                    if (!string.IsNullOrWhiteSpace(nr))
                        allowedRoutes.Add(nr);
                }

                if (allowedRoutes.Count > 0 && parsed.Count > 0)
                {
                    parsed = parsed
                        .Where(x => x != null && allowedRoutes.Contains(GroupFareWizardEngine.NormalizeMarketSemiRoute(x.MarketSemiRoute ?? "")))
                        .ToList();
                }
            }

            // Geçmiş 1 yıl veya İleri tarih talep gün/ay filtrelerini uygula
            parsed = FilterCompanyMetricsByDateRules(parsed, template, agencyRequests);

            if (parsed.Count > 0)
            {
                int distinctRoutes = parsed.Select(x => x.MarketSemiRoute).Distinct(StringComparer.OrdinalIgnoreCase).Count();
                string dateNote = "";
                bool isFw = string.Equals(dsTag, "FORWARD", StringComparison.OrdinalIgnoreCase);
                if (!isFw && template != null && template.FilterPastLastOneYear)
                {
                    dateNote = string.Format(" [Son 1 Yıl: {0:dd.MM.yyyy} ➔ {1:dd.MM.yyyy}]", DateTime.Today.AddYears(-1), DateTime.Today);
                }
                else if (isFw && template != null && template.FilterForwardToAgencyDatesAndMonths)
                {
                    dateNote = " [Talep Excel'i Gün/Ay Filtreli]";
                }
                statusMessage = string.Format(
                    "✅ Pivot düzenlendi ve {0:N0} uçuş/dönem satırı ({1} farklı parkur){2} başarıyla sihirbaza aktarıldı.",
                    parsed.Count,
                    distinctRoutes,
                    dateNote);
            }
            else if (string.IsNullOrWhiteSpace(statusMessage) || !statusMessage.StartsWith("❌"))
            {
                statusMessage = "⚠ Pivot düzenlendi ancak seçilen filtre kriterlerine uygun uçuş satırı (MARKET_SEMIROUTE, FLIGHT_YM/YMD, LF/UNIT_REV) bulunamadı.";
            }

            return parsed;
        }

        public static bool ApplyTemplateToExcelPivot(
            ExcelPivotTargetInfo target,
            ExcelPivotTemplate template,
            IEnumerable<string> agencyRoutes,
            bool bringExcelToFront,
            out List<KeyValuePair<int, List<string>>> extractedGridRows,
            out string statusMessage,
            IEnumerable<AgencyFareRequestInput> agencyRequests = null)
        {
            extractedGridRows = new List<KeyValuePair<int, List<string>>>();
            statusMessage = "";

            if (target == null)
            {
                statusMessage = "❌ Lütfen önce hedef bir Excel Pivot Tablosu veya dosya seçin.";
                return false;
            }
            if (template == null)
            {
                statusMessage = "❌ Lütfen uygulanacak bir Pivot şablonu seçin.";
                return false;
            }

            HashSet<string> routeFilterSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (template.FilterToLoadedAgencyRoutes && agencyRoutes != null)
            {
                foreach (string r in agencyRoutes)
                {
                    string nr = GroupFareWizardEngine.NormalizeMarketSemiRoute(r ?? "");
                    if (!string.IsNullOrWhiteSpace(nr))
                    {
                        routeFilterSet.Add(nr);
                        routeFilterSet.Add(nr.Replace("-", ""));
                    }
                }
            }

            object app = null;
            object wb = null;
            object ws = null;
            object pt = null;
            bool openedTempApp = false;

            try
            {
                if (!ResolveTargetComObjects(target, !bringExcelToFront, out app, out wb, out ws, out pt, out openedTempApp, out statusMessage))
                {
                    // Eğer Excel COM açılamadıysa ve hedef bir dosya ise doğrudan dosyadan oku
                    if (!string.IsNullOrWhiteSpace(target.WorkbookFullPath) && File.Exists(target.WorkbookFullPath))
                    {
                        List<CompanyFlightMetricRow> directRows = GroupFareWizardEngine.ParseCompanyFlightReport(
                            target.WorkbookFullPath,
                            template.TargetDataset ?? "PAST",
                            GroupFareWizardEngine.DefaultAircraftSeats);
                        if (directRows.Count > 0)
                        {
                            extractedGridRows = ConvertMetricsBackToGridRows(directRows);
                            statusMessage = "✅ Dosya doğrudan okundu.";
                            return true;
                        }
                    }
                    return false;
                }

                if (pt != null && !target.IsFlatSheetOnly)
                {
                    bool isOlap = false;
                    try
                    {
                        object pc = ComCall(pt, "PivotCache");
                        if (pc != null) isOlap = SafeComBool(pc, "OLAP", false);
                    }
                    catch { }

                    try { ComSet(app, "ScreenUpdating", false); } catch { }
                    try { ComSet(pt, "ManualUpdate", true); } catch { }

                    int matchedCount = 0;
                    List<string> missingFields = new List<string>();

                    if (isOlap)
                    {
                        if (routeFilterSet.Count == 0 && agencyRoutes != null)
                        {
                            foreach (string r in agencyRoutes)
                            {
                                string nr = GroupFareWizardEngine.NormalizeMarketSemiRoute(r ?? "");
                                if (!string.IsNullOrWhiteSpace(nr))
                                {
                                    routeFilterSet.Add(nr);
                                    routeFilterSet.Add(nr.Replace("-", ""));
                                }
                            }
                        }
                        ConfigureOlapPivotTable(pt, template, routeFilterSet, agencyRequests, ref matchedCount, missingFields);
                    }
                    else
                    {
                        ConfigureStandardPivotTable(pt, template, routeFilterSet, agencyRequests, ref matchedCount, missingFields);
                    }

                    // Tabular düzen ve etiket tekrarı
                    if (template.TabularAndRepeatLabels)
                    {
                        try { ComCall(pt, "RowAxisLayout", xlTabularRow); } catch { }
                        try { ComCall(pt, "RepeatAllLabels", xlRepeatLabels); } catch { }
                    }

                    try { ComSet(pt, "ManualUpdate", false); } catch { }
                    try { ComCall(pt, "Update"); } catch { }
                    try { ComSet(app, "ScreenUpdating", true); } catch { }

                    if (bringExcelToFront && !openedTempApp)
                    {
                        try
                        {
                            ComSet(app, "Visible", true);
                            ComCall(wb, "Activate");
                            ComCall(ws, "Activate");
                            int hwnd = SafeComInt(app, "Hwnd", 0);
                            if (hwnd != 0) SetForegroundWindow(new IntPtr(hwnd));
                        }
                        catch { }
                    }

                    object tableRange = null;
                    try { tableRange = ComGet(pt, "TableRange1"); } catch { }
                    if (tableRange == null)
                    {
                        try { tableRange = ComGet(pt, "TableRange2"); } catch { }
                    }

                    extractedGridRows = ReadWorksheetRangeRows(ws, tableRange);
                    ApplyPostExtractionFilters(extractedGridRows, template, routeFilterSet);

                    string missNote = missingFields.Count > 0
                        ? (" (Bulunamayan alanlar: " + string.Join(", ", missingFields.ToArray()) + ")")
                        : "";
                    statusMessage = string.Format(
                        "✅ '{0}' Pivot Tablosu şablona göre düzenlendi ({1} alan yerleştirildi){2}.",
                        target.PivotTableName,
                        matchedCount,
                        missNote);
                    return true;
                }
                else if (ws != null)
                {
                    extractedGridRows = ReadWorksheetRangeRows(ws, null);
                    ApplyPostExtractionFilters(extractedGridRows, template, routeFilterSet);
                    statusMessage = string.Format("✅ '{0}' sayfasından {1} satır okundu ve filtrelendi.", target.SheetName, extractedGridRows.Count);
                    return true;
                }
            }
            catch (Exception ex)
            {
                try { if (pt != null) ComSet(pt, "ManualUpdate", false); } catch { }
                try { if (app != null) ComSet(app, "ScreenUpdating", true); } catch { }
                statusMessage = "❌ Pivot otomasyonu sırasında hata: " + ex.Message;
                return false;
            }
            finally
            {
                if (openedTempApp && !bringExcelToFront)
                {
                    if (wb != null) { try { ComCall(wb, "Close", false); } catch { } }
                    if (app != null) { try { ComCall(app, "Quit"); } catch { } }
                }
            }

            return false;
        }

        // =====================================================================
        // 6. STANDART PİVOT TABLO ALAN YERLEŞTİRME & FİLTRELEME
        // =====================================================================
        private static void ConfigureStandardPivotTable(
            object pt,
            ExcelPivotTemplate template,
            HashSet<string> routeFilterSet,
            IEnumerable<AgencyFareRequestInput> agencyRequests,
            ref int matchedCount,
            List<string> missingFields)
        {
            // Mevcut tüm alanları indeksle
            Dictionary<string, object> fieldMap = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
            List<KeyValuePair<string, object>> fieldList = new List<KeyValuePair<string, object>>();

            object allFields = ComCall(pt, "PivotFields");
            int totalFields = SafeComInt(allFields, "Count", 0);
            for (int i = 1; i <= totalFields; i++)
            {
                object pf = null;
                try { pf = ComCall(allFields, "Item", i); } catch { }
                if (pf == null) continue;

                string name = SafeComString(pf, "Name");
                string srcName = SafeComString(pf, "SourceName");
                string caption = SafeComString(pf, "Caption");
                if (IsSyntheticValuesFieldName(name) && IsSyntheticValuesFieldName(srcName))
                    continue;

                if (!string.IsNullOrWhiteSpace(name))
                {
                    fieldMap[name] = pf;
                    fieldList.Add(new KeyValuePair<string, object>(name, pf));
                }
                if (!string.IsNullOrWhiteSpace(srcName))
                {
                    fieldMap[srcName] = pf;
                    fieldList.Add(new KeyValuePair<string, object>(srcName, pf));
                }
                if (!string.IsNullOrWhiteSpace(caption))
                {
                    fieldMap[caption] = pf;
                    fieldList.Add(new KeyValuePair<string, object>(caption, pf));
                }
            }

            // Eğer şablondaki satır ve değer alanlarından en az 1'i eşleşiyorsa mevcut düzeni temizle
            bool anyTemplateFieldExists = false;
            foreach (string rf in template.RowFields)
            {
                if (FindBestMatchingField(rf, fieldMap, fieldList) != null)
                {
                    anyTemplateFieldExists = true;
                    break;
                }
            }
            if (!anyTemplateFieldExists)
            {
                foreach (string vf in template.ValueFields)
                {
                    string cleanVf;
                    int fn;
                    ParseValueFieldSpec(vf, out cleanVf, out fn);
                    if (FindBestMatchingField(cleanVf, fieldMap, fieldList) != null)
                    {
                        anyTemplateFieldExists = true;
                        break;
                    }
                }
            }

            if (!anyTemplateFieldExists)
                return;

            // 1. Önce mevcut DataFields, RowFields, ColumnFields, PageFields temizle
            ClearStandardFieldCollection(ComGet(pt, "DataFields"));
            ClearStandardFieldCollection(ComGet(pt, "RowFields"));
            ClearStandardFieldCollection(ComGet(pt, "ColumnFields"));
            ClearStandardFieldCollection(ComGet(pt, "PageFields"));

            // 2. Filtre (PageFields) alanlarını yerleştir
            int pagePos = 1;
            foreach (string rawFilter in template.FilterSpecs)
            {
                if (string.IsNullOrWhiteSpace(rawFilter)) continue;
                string fieldSpec, filterValPart;
                SplitFilterSpec(rawFilter, out fieldSpec, out filterValPart);

                object pf = FindBestMatchingField(fieldSpec, fieldMap, fieldList);
                if (pf == null)
                {
                    missingFields.Add(fieldSpec);
                    continue;
                }

                try
                {
                    ComSet(pf, "Orientation", xlPageField);
                    try { ComSet(pf, "Position", pagePos++); } catch { }
                    matchedCount++;

                    if (!string.IsNullOrWhiteSpace(filterValPart))
                    {
                        ApplyStandardPivotFieldFilterValues(pf, SplitCsvFilterValues(filterValPart));
                    }
                }
                catch { }
            }

            // Tarih/Ay otomatik filtre kümelerini hazırla
            bool isForward = string.Equals(template.TargetDataset, "FORWARD", StringComparison.OrdinalIgnoreCase);
            List<DateTime> reqDates = null;
            List<string> reqYms = null;
            HashSet<int> reqYmKeys = null;
            if (isForward && template.FilterForwardToAgencyDatesAndMonths && agencyRequests != null)
            {
                ExtractAgencyRequestDatesAndMonths(agencyRequests, out reqDates, out reqYms, out reqYmKeys);
            }

            // 3. Satır (RowFields) alanlarını yerleştir
            int rowPos = 1;
            foreach (string rawRow in template.RowFields)
            {
                if (string.IsNullOrWhiteSpace(rawRow)) continue;
                string fieldSpec, inlineFilter;
                SplitFilterSpec(rawRow, out fieldSpec, out inlineFilter);

                object pf = FindBestMatchingField(fieldSpec, fieldMap, fieldList);
                if (pf == null)
                {
                    missingFields.Add(fieldSpec);
                    continue;
                }

                try
                {
                    ComSet(pf, "Orientation", xlRowField);
                    try { ComSet(pf, "Position", rowPos++); } catch { }
                    matchedCount++;

                    if (template.DisableSubtotals)
                    {
                        DisablePivotFieldSubtotals(pf);
                    }
                    if (template.TabularAndRepeatLabels)
                    {
                        try { ComSet(pf, "LayoutForm", xlTabularRow); } catch { }
                        try { ComSet(pf, "RepeatLabels", true); } catch { }
                    }

                    if (!string.IsNullOrWhiteSpace(inlineFilter))
                    {
                        ApplyStandardPivotFieldFilterValues(pf, SplitCsvFilterValues(inlineFilter));
                    }
                    else if (routeFilterSet != null && routeFilterSet.Count > 0 && IsRouteFieldName(fieldSpec))
                    {
                        ApplyStandardPivotFieldFilterValues(pf, routeFilterSet);
                    }
                    else if (!isForward && template.FilterPastLastOneYear && (IsMonthFieldName(fieldSpec) || IsDateFieldName(fieldSpec)))
                    {
                        ApplyStandardPivotFieldDateRangeFilter(pf, DateTime.Today.AddYears(-1).Date, DateTime.Today.Date, IsMonthFieldName(fieldSpec));
                    }
                    else if (isForward && template.FilterForwardToAgencyDatesAndMonths && reqYmKeys != null && reqYmKeys.Count > 0 &&
                             (IsMonthFieldName(fieldSpec) || IsDateFieldName(fieldSpec)))
                    {
                        ApplyStandardPivotFieldAgencyDatesFilter(pf, reqDates, reqYmKeys, IsMonthFieldName(fieldSpec), template.FilterForwardStrictExactDaysOnly);
                    }
                }
                catch { }
            }

            // 4. Sütun (ColumnFields) alanlarını yerleştir
            int colPos = 1;
            foreach (string rawCol in template.ColumnFields)
            {
                if (string.IsNullOrWhiteSpace(rawCol)) continue;
                string fieldSpec, inlineFilter;
                SplitFilterSpec(rawCol, out fieldSpec, out inlineFilter);

                object pf = FindBestMatchingField(fieldSpec, fieldMap, fieldList);
                if (pf == null)
                {
                    missingFields.Add(fieldSpec);
                    continue;
                }

                try
                {
                    ComSet(pf, "Orientation", xlColumnField);
                    try { ComSet(pf, "Position", colPos++); } catch { }
                    matchedCount++;

                    if (!string.IsNullOrWhiteSpace(inlineFilter))
                    {
                        ApplyStandardPivotFieldFilterValues(pf, SplitCsvFilterValues(inlineFilter));
                    }
                }
                catch { }
            }

            // 5. Değer (Values / DataFields) alanlarını yerleştir
            foreach (string rawVal in template.ValueFields)
            {
                if (string.IsNullOrWhiteSpace(rawVal)) continue;
                string fieldSpec;
                int desiredFunc;
                ParseValueFieldSpec(rawVal, out fieldSpec, out desiredFunc);

                object pf = FindBestMatchingField(fieldSpec, fieldMap, fieldList);
                if (pf == null)
                {
                    missingFields.Add(fieldSpec);
                    continue;
                }

                try
                {
                    object df = ComCall(pt, "AddDataField", pf);
                    if (df != null && desiredFunc != 0)
                    {
                        try { ComSet(df, "Function", desiredFunc); } catch { }
                    }
                    matchedCount++;
                }
                catch
                {
                    try
                    {
                        ComSet(pf, "Orientation", xlDataField);
                        matchedCount++;
                    }
                    catch { }
                }
            }
        }

        private static void ClearStandardFieldCollection(object collection)
        {
            if (collection == null) return;
            try
            {
                int count = SafeComInt(collection, "Count", 0);
                for (int i = count; i >= 1; i--)
                {
                    try
                    {
                        object pf = ComCall(collection, "Item", i);
                        if (pf == null) continue;
                        string name = SafeComString(pf, "Name");
                        if (IsSyntheticValuesFieldName(name)) continue;
                        ComSet(pf, "Orientation", xlHidden);
                    }
                    catch { }
                }
            }
            catch { }
        }

        private static void DisablePivotFieldSubtotals(object pf)
        {
            if (pf == null) return;
            try
            {
                // Subtotals(1) = Automatic subtotal. False yapıldığında tüm ara toplamlar kapanır.
                InvokeExcelComMember(
                    pf,
                    "Subtotals",
                    BindingFlags.SetProperty | BindingFlags.Public | BindingFlags.Instance,
                    new object[] { 1, false });
            }
            catch
            {
                try
                {
                    bool[] subs = new bool[12];
                    ComSet(pf, "Subtotals", subs);
                }
                catch { }
            }
        }

        private static void ApplyStandardPivotFieldFilterValues(object pf, ICollection<string> allowedValues)
        {
            if (pf == null || allowedValues == null || allowedValues.Count == 0)
                return;

            HashSet<string> normAllowed = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string v in allowedValues)
            {
                if (!string.IsNullOrWhiteSpace(v))
                {
                    normAllowed.Add(v.Trim());
                    normAllowed.Add(NormFieldKey(v));
                }
            }

            try { ComCall(pf, "ClearAllFilters"); } catch { }

            // Tek değer varsa ve PageField ise CurrentPage ile hızlı seçmeyi dene
            if (allowedValues.Count == 1 && SafeComInt(pf, "Orientation", 0) == xlPageField)
            {
                string singleVal = allowedValues.First().Trim();
                try
                {
                    ComSet(pf, "CurrentPage", singleVal);
                    return;
                }
                catch { }
            }

            try { ComSet(pf, "EnableMultiplePageItems", true); } catch { }

            try
            {
                object pivotItems = ComCall(pf, "PivotItems");
                int itemCount = SafeComInt(pivotItems, "Count", 0);
                if (itemCount <= 0 || itemCount > 5000)
                    return;

                // Önce eşleşen en az 1 öğe var mı kontrol et ve onu görünür yap
                List<KeyValuePair<object, bool>> itemMatches = new List<KeyValuePair<object, bool>>(itemCount);
                int matchCount = 0;
                for (int i = 1; i <= itemCount; i++)
                {
                    object pi = null;
                    try { pi = ComCall(pivotItems, "Item", i); } catch { }
                    if (pi == null) continue;

                    string itemName = SafeComString(pi, "Name");
                    string itemCap = SafeComString(pi, "Caption");
                    bool isMatch = normAllowed.Contains(itemName) ||
                                   normAllowed.Contains(itemCap) ||
                                   normAllowed.Contains(NormFieldKey(itemName)) ||
                                   normAllowed.Contains(NormFieldKey(itemCap));
                    if (isMatch) matchCount++;
                    itemMatches.Add(new KeyValuePair<object, bool>(pi, isMatch));
                }

                if (matchCount == 0)
                    return;

                // Excel'de tüm PivotItem'lar gizlenemez; önce eşleşenleri Visible=true yap, sonra eşleşmeyenleri gizle
                foreach (KeyValuePair<object, bool> kv in itemMatches)
                {
                    if (kv.Value)
                    {
                        try { ComSet(kv.Key, "Visible", true); } catch { }
                    }
                }
                foreach (KeyValuePair<object, bool> kv in itemMatches)
                {
                    if (!kv.Value)
                    {
                        try { ComSet(kv.Key, "Visible", false); } catch { }
                    }
                }
            }
            catch { }
        }

        // =====================================================================
        // 7. OLAP KÜP / VERİ MODELİ PİVOT TABLO ALAN YERLEŞTİRME
        // =====================================================================
        private static string StripMeasurePrefix(string leaf)
        {
            if (string.IsNullOrWhiteSpace(leaf)) return "";
            string s = leaf.Trim();
            string[] prefixes = new string[]
            {
                "Sum of ", "Average of ", "Avg of ", "Count of ", "Max of ", "Min of ", "Toplam ", "Ortalama "
            };
            foreach (string p in prefixes)
            {
                if (s.StartsWith(p, StringComparison.OrdinalIgnoreCase) && s.Length > p.Length)
                    return s.Substring(p.Length).Trim();
            }
            return s;
        }

        private static void ConfigureOlapPivotTable(
            object pt,
            ExcelPivotTemplate template,
            HashSet<string> routeFilterSet,
            IEnumerable<AgencyFareRequestInput> agencyRequests,
            ref int matchedCount,
            List<string> missingFields)
        {
            Dictionary<string, object> dimMap = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
            List<KeyValuePair<string, object>> dimList = new List<KeyValuePair<string, object>>();
            Dictionary<string, object> measMap = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
            List<KeyValuePair<string, object>> measList = new List<KeyValuePair<string, object>>();

            object cubeFields = ComGet(pt, "CubeFields");
            int cfCount = SafeComInt(cubeFields, "Count", 0);

            // Aktif kullanılan ana boyut tablosu ön ekini tespit et (örn. "[DATA]" veya "[Append1]")
            string activeTablePrefix = "";
            for (int i = 1; i <= cfCount; i++)
            {
                object cf = null;
                try { cf = ComCall(cubeFields, "Item", i); } catch { }
                if (cf == null) continue;
                string nm = SafeComString(cf, "Name");
                if (string.IsNullOrWhiteSpace(nm) || nm.StartsWith("[Measures].", StringComparison.OrdinalIgnoreCase))
                    continue;
                int orient = SafeComInt(cf, "Orientation", xlHidden);
                if (orient != xlHidden)
                {
                    int dotIdx = nm.IndexOf('.');
                    if (dotIdx > 0)
                    {
                        activeTablePrefix = nm.Substring(0, dotIdx);
                        break;
                    }
                }
            }

            // CubeFields'ları önce aktif tablo, sonra diğer tablolar olacak şekilde 2 geçişte indeksle
            for (int pass = 0; pass < 2; pass++)
            {
                for (int i = 1; i <= cfCount; i++)
                {
                    object cf = null;
                    try { cf = ComCall(cubeFields, "Item", i); } catch { }
                    if (cf == null) continue;

                    string name = SafeComString(cf, "Name");
                    string caption = SafeComString(cf, "Caption");
                    string leaf = ExtractLeafToken(name);
                    if (string.IsNullOrWhiteSpace(name)) continue;

                    bool isMeasure = name.StartsWith("[Measures].", StringComparison.OrdinalIgnoreCase);
                    if (isMeasure)
                    {
                        if (pass > 0) continue;
                        if (!measMap.ContainsKey(name))
                        {
                            measMap[name] = cf;
                            measList.Add(new KeyValuePair<string, object>(name, cf));
                        }
                        if (!string.IsNullOrWhiteSpace(caption) && !measMap.ContainsKey(caption))
                        {
                            measMap[caption] = cf;
                            measList.Add(new KeyValuePair<string, object>(caption, cf));
                        }
                        if (!string.IsNullOrWhiteSpace(leaf))
                        {
                            if (!measMap.ContainsKey(leaf))
                            {
                                measMap[leaf] = cf;
                                measList.Add(new KeyValuePair<string, object>(leaf, cf));
                            }
                            string strippedLeaf = StripMeasurePrefix(leaf);
                            if (!string.IsNullOrWhiteSpace(strippedLeaf) && !measMap.ContainsKey(strippedLeaf))
                            {
                                measMap[strippedLeaf] = cf;
                                measList.Add(new KeyValuePair<string, object>(strippedLeaf, cf));
                            }
                        }
                    }
                    else
                    {
                        bool isFromActiveTable = !string.IsNullOrWhiteSpace(activeTablePrefix) &&
                                                 name.StartsWith(activeTablePrefix + ".", StringComparison.OrdinalIgnoreCase);
                        if (pass == 0 && !isFromActiveTable && !string.IsNullOrWhiteSpace(activeTablePrefix))
                            continue;
                        if (pass == 1 && (isFromActiveTable || string.IsNullOrWhiteSpace(activeTablePrefix)))
                            continue;

                        if (!dimMap.ContainsKey(name))
                        {
                            dimMap[name] = cf;
                            dimList.Add(new KeyValuePair<string, object>(name, cf));
                        }
                        if (!string.IsNullOrWhiteSpace(caption) && !dimMap.ContainsKey(caption))
                        {
                            dimMap[caption] = cf;
                            dimList.Add(new KeyValuePair<string, object>(caption, cf));
                        }
                        if (!string.IsNullOrWhiteSpace(leaf) && !dimMap.ContainsKey(leaf))
                        {
                            dimMap[leaf] = cf;
                            dimList.Add(new KeyValuePair<string, object>(leaf, cf));
                        }
                    }
                }
            }

            List<KeyValuePair<string, object>> resolvedRows = new List<KeyValuePair<string, object>>();
            HashSet<string> wantedRowColNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (string rawRow in template.RowFields)
            {
                if (string.IsNullOrWhiteSpace(rawRow)) continue;
                string fieldSpec, inlineFilter;
                SplitFilterSpec(rawRow, out fieldSpec, out inlineFilter);
                object cf = FindBestMatchingField(fieldSpec, dimMap, dimList);
                if (cf != null)
                {
                    resolvedRows.Add(new KeyValuePair<string, object>(rawRow, cf));
                    wantedRowColNames.Add(SafeComString(cf, "Name"));
                }
                else
                {
                    missingFields.Add(fieldSpec);
                }
            }

            if (resolvedRows.Count == 0) return;

            List<KeyValuePair<string, object>> resolvedCols = new List<KeyValuePair<string, object>>();
            foreach (string rawCol in template.ColumnFields)
            {
                if (string.IsNullOrWhiteSpace(rawCol)) continue;
                string fieldSpec, inlineFilter;
                SplitFilterSpec(rawCol, out fieldSpec, out inlineFilter);
                object cf = FindBestMatchingField(fieldSpec, dimMap, dimList);
                if (cf != null)
                {
                    resolvedCols.Add(new KeyValuePair<string, object>(rawCol, cf));
                    wantedRowColNames.Add(SafeComString(cf, "Name"));
                }
                else
                {
                    missingFields.Add(fieldSpec);
                }
            }

            // 1. Değer (Measures / xlDataField) alanlarını kontrol et.
            // Mevcut xlDataField alanlarını koru (böylece _L geçen yıl sütunları da korunur ve 23 küp yeniden hesaplaması önlenir).
            foreach (string rawVal in template.ValueFields)
            {
                if (string.IsNullOrWhiteSpace(rawVal)) continue;
                string fieldSpec;
                int desiredFunc;
                ParseValueFieldSpec(rawVal, out fieldSpec, out desiredFunc);

                object cf = FindBestMatchingField(fieldSpec, measMap, measList);
                if (cf == null)
                {
                    missingFields.Add(fieldSpec);
                    continue;
                }

                try
                {
                    if (SafeComInt(cf, "Orientation", xlHidden) != xlDataField)
                    {
                        ComSet(cf, "Orientation", xlDataField);
                    }
                    matchedCount++;
                }
                catch { }
            }

            // 2. Mevcut RowFields (1) ve ColumnFields (2) üzerindeki tüm alanları önce gizle (xlHidden = 0).
            // PageFields (3) üzerindeki rapor filtrelerini (MAX_CALLDATE=TRUE, TARIFE, DOM_INT vb.) koru!
            for (int i = cfCount; i >= 1; i--)
            {
                try
                {
                    object cf = ComCall(cubeFields, "Item", i);
                    if (cf == null) continue;
                    int orient = SafeComInt(cf, "Orientation", xlHidden);
                    if (orient == xlRowField || orient == xlColumnField)
                    {
                        ComSet(cf, "Orientation", xlHidden);
                    }
                }
                catch { }
            }

            // İleri tarihli küplerde MAX_CALLDATE alanı varsa ve gizliyse PageField olarak ekle (en güncel snapshot için)
            object cfMaxCallDate;
            if (dimMap.TryGetValue("MAX_CALLDATE", out cfMaxCallDate) && cfMaxCallDate != null)
            {
                try
                {
                    if (SafeComInt(cfMaxCallDate, "Orientation", xlHidden) == xlHidden)
                    {
                        ComSet(cfMaxCallDate, "Orientation", xlPageField);
                        string mcName = SafeComString(cfMaxCallDate, "Name");
                        try { ComSet(cfMaxCallDate, "CurrentPageName", mcName + ".&[TRUE]"); } catch { }
                    }
                }
                catch { }
            }

            // Şablonda tanımlı özel PageField filtreleri varsa yerleştir
            foreach (string rawFilter in template.FilterSpecs)
            {
                if (string.IsNullOrWhiteSpace(rawFilter)) continue;
                string fieldSpec, filterVal;
                SplitFilterSpec(rawFilter, out fieldSpec, out filterVal);

                object cf = FindBestMatchingField(fieldSpec, dimMap, dimList);
                if (cf == null)
                {
                    missingFields.Add(fieldSpec);
                    continue;
                }

                try
                {
                    string cfName = SafeComString(cf, "Name");
                    if (!wantedRowColNames.Contains(cfName))
                    {
                        if (SafeComInt(cf, "Orientation", xlHidden) != xlPageField)
                            ComSet(cf, "Orientation", xlPageField);
                        matchedCount++;
                    }
                }
                catch { }
            }

            bool isForward = string.Equals(template.TargetDataset, "FORWARD", StringComparison.OrdinalIgnoreCase);
            List<DateTime> reqDates = null;
            List<string> reqYms = null;
            HashSet<int> reqYmKeys = null;
            if (isForward && template.FilterForwardToAgencyDatesAndMonths && agencyRequests != null)
            {
                ExtractAgencyRequestDatesAndMonths(agencyRequests, out reqDates, out reqYms, out reqYmKeys);
            }

            object pfs = null;
            try { pfs = ComCall(pt, "PivotFields"); } catch { }

            // 3. Satır (RowFields) alanlarını KADEMELİ (Progressive) olarak yerleştir ve her adımda filtrele!
            // Böylece OLAP küpünde 1.273 parkur x 58 ay x 1.800 gün çapraz patlaması hiç oluşmaz.
            int rowPos = 1;
            foreach (KeyValuePair<string, object> rowItem in resolvedRows)
            {
                string rawRow = rowItem.Key;
                object cf = rowItem.Value;
                string fieldSpec, inlineFilter;
                SplitFilterSpec(rawRow, out fieldSpec, out inlineFilter);
                string cfName = SafeComString(cf, "Name");

                object pf = null;
                if (pfs != null && !string.IsNullOrWhiteSpace(cfName))
                {
                    try { pf = ComCall(pfs, "Item", cfName); } catch { }
                }

                try
                {
                    ComSet(pt, "ManualUpdate", true);
                    ComSet(cf, "Orientation", xlRowField);
                    try { ComSet(cf, "Position", rowPos); } catch { }
                    matchedCount++;

                    if (pf != null)
                    {
                        try { ComCall(pf, "ClearAllFilters"); } catch { }
                        try { ComCall(cf, "ClearManualFilter"); } catch { }
                        if (template.DisableSubtotals)
                        {
                            DisablePivotFieldSubtotals(pf);
                        }
                        if (template.TabularAndRepeatLabels)
                        {
                            try { ComSet(pf, "LayoutForm", xlTabularRow); } catch { }
                            try { ComSet(pf, "RepeatLabels", true); } catch { }
                        }
                    }

                    if (template.TabularAndRepeatLabels)
                    {
                        try { ComCall(pt, "RowAxisLayout", xlTabularRow); } catch { }
                        try { ComCall(pt, "RepeatAllLabels", xlRepeatLabels); } catch { }
                    }

                    // Bu satır alanı için OLAP VisibleItemsList filtresi gerekiyor mu kontrol et
                    bool needInline = !string.IsNullOrWhiteSpace(inlineFilter);
                    bool needRoute = !needInline && routeFilterSet != null && routeFilterSet.Count > 0 && IsRouteFieldName(fieldSpec);
                    bool needPastYm = !needInline && !isForward && template.FilterPastLastOneYear && IsMonthFieldName(fieldSpec);
                    bool needFwYm = !needInline && isForward && template.FilterForwardToAgencyDatesAndMonths &&
                                    reqYmKeys != null && reqYmKeys.Count > 0 && IsMonthFieldName(fieldSpec);
                    bool needFwYmd = !needInline && isForward && template.FilterForwardToAgencyDatesAndMonths &&
                                     template.FilterForwardStrictExactDaysOnly && reqDates != null && reqDates.Count > 0 && IsDateFieldName(fieldSpec);

                    if (pf != null && (needInline || needRoute || needPastYm || needFwYm || needFwYmd))
                    {
                        ApplyOlapProgressiveFieldFilter(
                            pt,
                            pf,
                            cfName,
                            rowPos,
                            needInline ? SplitCsvFilterValues(inlineFilter) : null,
                            needRoute ? routeFilterSet : null,
                            needPastYm,
                            needFwYm ? reqYmKeys : null,
                            needFwYmd ? reqDates : null);
                    }

                    rowPos++;
                }
                catch { }
            }

            // 4. Sütun (ColumnFields) alanlarını yerleştir
            int colPos = 1;
            foreach (KeyValuePair<string, object> colItem in resolvedCols)
            {
                object cf = colItem.Value;
                try
                {
                    ComSet(pt, "ManualUpdate", true);
                    ComSet(cf, "Orientation", xlColumnField);
                    try { ComSet(cf, "Position", colPos++); } catch { }
                    matchedCount++;
                }
                catch { }
            }
        }

        private static void ApplyOlapProgressiveFieldFilter(
            object pt,
            object pf,
            string cfName,
            int currentRowPos,
            HashSet<string> inlineAllowed,
            HashSet<string> routeAllowed,
            bool filterPastLastOneYear,
            HashSet<int> forwardYmKeys,
            List<DateTime> forwardExactDates)
        {
            if (pt == null || pf == null || string.IsNullOrWhiteSpace(cfName))
                return;

            try
            {
                // Tabloyu mevcut seviyeye kadar hesaplatıp küpte gerçekten var olan üye adlarını (member) oku
                ComSet(pt, "ManualUpdate", false);
                object tr = ComGet(pt, "TableRange1");
                if (tr == null) return;

                object valObj = null;
                try { valObj = ComGet(tr, "Value2"); } catch { }
                if (valObj == null)
                {
                    try { valObj = ComGet(tr, "Value"); } catch { }
                }

                Array arr = valObj as Array;
                if (arr == null || arr.Rank != 2)
                    return;

                int rLow = arr.GetLowerBound(0);
                int rHigh = arr.GetUpperBound(0);
                int cLow = arr.GetLowerBound(1);
                int cHigh = arr.GetUpperBound(1);
                int maxColScan = Math.Min(cHigh, cLow + currentRowPos);

                HashSet<string> allDistinctMembers = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                List<string> matchedMdxList = new List<string>();
                HashSet<string> matchedMdxSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                // Past 1-year için tüm ayları ayrıca sakla (eğer küpteki en güncel ay 1 yıl öncesinden eskiyse en son 12 ayı seçmek için)
                List<KeyValuePair<int, string>> allCubeYms = new List<KeyValuePair<int, string>>();
                int startYm = DateTime.Today.AddYears(-1).Year * 100 + DateTime.Today.AddYears(-1).Month;
                int endYm = DateTime.Today.Year * 100 + DateTime.Today.Month;
                HashSet<DateTime> exactDateSet = forwardExactDates != null ? new HashSet<DateTime>(forwardExactDates) : null;

                for (int r = rLow; r <= rHigh; r++)
                {
                    for (int c = cLow; c <= maxColScan; c++)
                    {
                        object cellObj = arr.GetValue(r, c);
                        if (cellObj == null) continue;
                        string s = FormatExcelComCellValue(cellObj).Trim();
                        if (string.IsNullOrWhiteSpace(s)) continue;
                        if (s.IndexOf("Total", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            s.IndexOf("Toplam", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            s.StartsWith("[", StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }

                        if (routeAllowed != null)
                        {
                            string normR = GroupFareWizardEngine.NormalizeMarketSemiRoute(s);
                            if (Regex.IsMatch(normR, @"^[A-Z]{3}-[A-Z]{3}$"))
                            {
                                allDistinctMembers.Add(s);
                                if (routeAllowed.Contains(s) || routeAllowed.Contains(normR) || routeAllowed.Contains(normR.Replace("-", "")))
                                {
                                    string mdx = cfName + ".&[" + s + "]";
                                    if (matchedMdxSet.Add(mdx))
                                        matchedMdxList.Add(mdx);
                                }
                            }
                        }
                        else if (filterPastLastOneYear || forwardYmKeys != null)
                        {
                            if (s.Length >= 5 && s.Length <= 7)
                            {
                                int y, m;
                                GroupFareWizardEngine.NormalizeFlightYm(s, null, out y, out m);
                                if (y >= 2000 && m >= 1 && m <= 12)
                                {
                                    int ym = y * 100 + m;
                                    if (allDistinctMembers.Add(s))
                                        allCubeYms.Add(new KeyValuePair<int, string>(ym, s));

                                    bool isMatch = filterPastLastOneYear
                                        ? (ym >= startYm && ym <= endYm)
                                        : forwardYmKeys.Contains(ym);
                                    if (isMatch)
                                    {
                                        string mdx = cfName + ".&[" + s + "]";
                                        if (matchedMdxSet.Add(mdx))
                                            matchedMdxList.Add(mdx);
                                    }
                                }
                            }
                        }
                        else if (exactDateSet != null)
                        {
                            DateTime dt;
                            if (GroupFareWizardEngine.TryParseFlexibleDate(s, out dt))
                            {
                                allDistinctMembers.Add(s);
                                if (exactDateSet.Contains(dt.Date))
                                {
                                    string mdx = cfName + ".&[" + s + "]";
                                    if (matchedMdxSet.Add(mdx))
                                        matchedMdxList.Add(mdx);
                                }
                            }
                        }
                        else if (inlineAllowed != null)
                        {
                            allDistinctMembers.Add(s);
                            if (inlineAllowed.Contains(s) || inlineAllowed.Contains(NormFieldKey(s)))
                            {
                                string mdx = cfName + ".&[" + s + "]";
                                if (matchedMdxSet.Add(mdx))
                                    matchedMdxList.Add(mdx);
                            }
                        }
                    }
                }

                // Eğer geçmiş 1 yıl filtresinde küpteki veriler bugünden eski bir döneme aitse küpteki en güncel 12 ayı seç
                if (filterPastLastOneYear && matchedMdxList.Count == 0 && allCubeYms.Count > 0)
                {
                    int maxYm = allCubeYms.Max(x => x.Key);
                    int maxY = maxYm / 100;
                    int maxM = maxYm % 100;
                    DateTime maxDt = new DateTime(maxY, maxM, 1);
                    DateTime minDt = maxDt.AddMonths(-12);
                    int minYm = minDt.Year * 100 + minDt.Month;
                    foreach (KeyValuePair<int, string> kv in allCubeYms)
                    {
                        if (kv.Key >= minYm && kv.Key <= maxYm)
                        {
                            string mdx = cfName + ".&[" + kv.Value + "]";
                            if (matchedMdxSet.Add(mdx))
                                matchedMdxList.Add(mdx);
                        }
                    }
                }

                if (matchedMdxList.Count > 0 && matchedMdxList.Count < allDistinctMembers.Count)
                {
                    ComSet(pt, "ManualUpdate", true);
                    ComSet(pf, "VisibleItemsList", matchedMdxList.ToArray());
                }
            }
            catch { }
        }

        // =====================================================================
        // 8. ESNEK ALAN EŞLEŞTİRME, SPEC PARSE VE GRID OKUMA YARDIMCILARI
        // =====================================================================
        private static object FindBestMatchingField(
            string candidateSpec,
            Dictionary<string, object> exactMap,
            List<KeyValuePair<string, object>> allFields)
        {
            if (string.IsNullOrWhiteSpace(candidateSpec))
                return null;

            // "/" veya "|" ile ayrılmış alternatif alan adlarını sırayla dene (örn: "MARKET_SEMIROUTE / PARKUR / ROUTE")
            string[] alternatives = candidateSpec.Split(new char[] { '/', '|' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (string rawAlt in alternatives)
            {
                string alt = rawAlt.Trim();
                if (string.IsNullOrWhiteSpace(alt)) continue;

                object exactObj;
                if (exactMap.TryGetValue(alt, out exactObj))
                    return exactObj;

                string normAlt = NormFieldKey(alt);
                if (string.IsNullOrWhiteSpace(normAlt)) continue;

                // 1. Tam normalize eşleşme
                foreach (KeyValuePair<string, object> kv in allFields)
                {
                    if (NormFieldKey(kv.Key) == normAlt || NormFieldKey(ExtractLeafToken(kv.Key)) == normAlt)
                        return kv.Value;
                }

                // 2. Kelime / son ek eşleşmesi (örn. "[Market].[MARKET_SEMIROUTE]")
                foreach (KeyValuePair<string, object> kv in allFields)
                {
                    string nk = NormFieldKey(kv.Key);
                    if (nk.EndsWith(" " + normAlt, StringComparison.OrdinalIgnoreCase) ||
                        nk.StartsWith(normAlt + " ", StringComparison.OrdinalIgnoreCase))
                    {
                        return kv.Value;
                    }
                }
            }

            return null;
        }

        public static string NormFieldKey(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return "";
            string u = s.Trim().ToUpperInvariant()
                .Replace("İ", "I").Replace("ı", "I")
                .Replace("Ş", "S").Replace("ş", "S")
                .Replace("Ğ", "G").Replace("ğ", "G")
                .Replace("Ü", "U").Replace("ü", "U")
                .Replace("Ö", "O").Replace("ö", "O")
                .Replace("Ç", "C").Replace("ç", "C")
                .Replace("_", " ")
                .Replace("-", " ")
                .Replace(".", " ")
                .Replace("[", " ")
                .Replace("]", " ");
            return Regex.Replace(u, @"\s+", " ").Trim();
        }

        private static string ExtractLeafToken(string olapName)
        {
            if (string.IsNullOrWhiteSpace(olapName)) return "";
            MatchCollection mc = Regex.Matches(olapName, @"\[([^\[\]]+)\]");
            if (mc.Count > 0)
                return mc[mc.Count - 1].Groups[1].Value.Trim();
            return olapName.Trim();
        }

        private static void SplitFilterSpec(string raw, out string fieldPart, out string valuesPart)
        {
            fieldPart = (raw ?? "").Trim();
            valuesPart = "";
            if (string.IsNullOrWhiteSpace(fieldPart)) return;

            int eqIdx = fieldPart.IndexOf('=');
            if (eqIdx > 0)
            {
                valuesPart = fieldPart.Substring(eqIdx + 1).Trim();
                fieldPart = fieldPart.Substring(0, eqIdx).Trim();
            }
        }

        private static HashSet<string> SplitCsvFilterValues(string valuesPart)
        {
            HashSet<string> set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (string.IsNullOrWhiteSpace(valuesPart)) return set;

            string[] parts = valuesPart.Split(new char[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (string p in parts)
            {
                string t = p.Trim();
                if (!string.IsNullOrWhiteSpace(t))
                    set.Add(t);
            }
            return set;
        }

        private static void ParseValueFieldSpec(string rawVal, out string cleanFieldSpec, out int excelFunc)
        {
            cleanFieldSpec = (rawVal ?? "").Trim();
            excelFunc = 0;

            if (cleanFieldSpec.StartsWith("SUM:", StringComparison.OrdinalIgnoreCase) ||
                cleanFieldSpec.StartsWith("TOP:", StringComparison.OrdinalIgnoreCase))
            {
                excelFunc = xlSum;
                cleanFieldSpec = cleanFieldSpec.Substring(4).Trim();
            }
            else if (cleanFieldSpec.StartsWith("AVG:", StringComparison.OrdinalIgnoreCase) ||
                     cleanFieldSpec.StartsWith("ORT:", StringComparison.OrdinalIgnoreCase))
            {
                excelFunc = xlAverage;
                cleanFieldSpec = cleanFieldSpec.Substring(4).Trim();
            }
            else if (cleanFieldSpec.StartsWith("COUNT:", StringComparison.OrdinalIgnoreCase) ||
                     cleanFieldSpec.StartsWith("SAY:", StringComparison.OrdinalIgnoreCase))
            {
                excelFunc = xlCount;
                cleanFieldSpec = cleanFieldSpec.Substring(cleanFieldSpec.IndexOf(':') + 1).Trim();
            }
            else
            {
                string nk = NormFieldKey(cleanFieldSpec);
                if (nk.Contains("LF") || nk.Contains("DF") || nk.Contains("DOLULUK") ||
                    nk.Contains("UNIT REV") || nk.Contains("BIRIM GELIR") || nk.Contains("ORTALAMA UCRET") || nk.Contains("RASK"))
                {
                    excelFunc = xlAverage;
                }
                else
                {
                    excelFunc = xlSum;
                }
            }
        }

        private static bool IsRouteFieldName(string fieldSpec)
        {
            string nk = NormFieldKey(fieldSpec).Replace(" ", "");
            return nk.Contains("SEMIROUTE") || nk.Contains("PARKUR") || nk.Contains("ROUTE") || nk.Contains("ROTA") || nk.Contains("HAT");
        }

        private static bool IsMonthFieldName(string fieldSpec)
        {
            string nk = NormFieldKey(fieldSpec).Replace(" ", "");
            return nk.Contains("FLIGHTYM") || nk.Contains("FLTYM") || nk == "YM" || nk.Contains("YEARMONTH") ||
                   nk.Contains("YILAY") || nk == "AY" || fieldSpec.IndexOf("FLIGHT_YM", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static bool IsDateFieldName(string fieldSpec)
        {
            string nk = NormFieldKey(fieldSpec).Replace(" ", "");
            return nk.Contains("FLIGHTYMD") || nk.Contains("FLTYMD") || nk == "YMD" || nk.Contains("FLIGHTDATE") ||
                   nk.Contains("FLTDATE") || nk.Contains("TARIH") || nk == "DATE" || fieldSpec.IndexOf("FLIGHT_YMD", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static void ApplyStandardPivotFieldDateRangeFilter(object pf, DateTime startDate, DateTime endDate, bool isMonthField)
        {
            if (pf == null) return;
            try { ComCall(pf, "ClearAllFilters"); } catch { }
            try { ComSet(pf, "EnableMultiplePageItems", true); } catch { }

            try
            {
                object pivotItems = ComCall(pf, "PivotItems");
                int itemCount = SafeComInt(pivotItems, "Count", 0);
                if (itemCount <= 0 || itemCount > 5000) return;

                int startYm = startDate.Year * 100 + startDate.Month;
                int endYm = endDate.Year * 100 + endDate.Month;

                List<KeyValuePair<object, bool>> itemMatches = new List<KeyValuePair<object, bool>>(itemCount);
                int matchCount = 0;

                for (int i = 1; i <= itemCount; i++)
                {
                    object pi = null;
                    try { pi = ComCall(pivotItems, "Item", i); } catch { }
                    if (pi == null) continue;

                    string rawName = SafeComString(pi, "Name");
                    string rawCap = SafeComString(pi, "Caption");
                    string textToCheck = !string.IsNullOrWhiteSpace(rawCap) ? rawCap : rawName;

                    bool isMatch = false;
                    if (isMonthField)
                    {
                        int y, m;
                        GroupFareWizardEngine.NormalizeFlightYm(textToCheck, null, out y, out m);
                        if (y <= 0 || m <= 0)
                            GroupFareWizardEngine.NormalizeFlightYm(rawName, null, out y, out m);
                        if (y >= 2000 && m >= 1 && m <= 12)
                        {
                            int ym = y * 100 + m;
                            isMatch = (ym >= startYm && ym <= endYm);
                        }
                    }
                    else
                    {
                        DateTime dt;
                        if (GroupFareWizardEngine.TryParseFlexibleDate(textToCheck, out dt) ||
                            GroupFareWizardEngine.TryParseFlexibleDate(rawName, out dt))
                        {
                            isMatch = (dt.Date >= startDate.Date && dt.Date <= endDate.Date);
                        }
                    }

                    if (isMatch) matchCount++;
                    itemMatches.Add(new KeyValuePair<object, bool>(pi, isMatch));
                }

                if (matchCount == 0) return;

                foreach (KeyValuePair<object, bool> kv in itemMatches)
                {
                    if (kv.Value) { try { ComSet(kv.Key, "Visible", true); } catch { } }
                }
                foreach (KeyValuePair<object, bool> kv in itemMatches)
                {
                    if (!kv.Value) { try { ComSet(kv.Key, "Visible", false); } catch { } }
                }
            }
            catch { }
        }

        private static void ApplyStandardPivotFieldAgencyDatesFilter(
            object pf,
            List<DateTime> reqDates,
            HashSet<int> reqYmKeys,
            bool isMonthField,
            bool strictExactDaysOnly)
        {
            if (pf == null || reqYmKeys == null || reqYmKeys.Count == 0) return;
            try { ComCall(pf, "ClearAllFilters"); } catch { }
            try { ComSet(pf, "EnableMultiplePageItems", true); } catch { }

            try
            {
                object pivotItems = ComCall(pf, "PivotItems");
                int itemCount = SafeComInt(pivotItems, "Count", 0);
                if (itemCount <= 0 || itemCount > 5000) return;

                HashSet<DateTime> reqDateSet = reqDates != null ? new HashSet<DateTime>(reqDates) : new HashSet<DateTime>();
                List<KeyValuePair<object, bool>> itemMatches = new List<KeyValuePair<object, bool>>(itemCount);
                int matchCount = 0;

                for (int i = 1; i <= itemCount; i++)
                {
                    object pi = null;
                    try { pi = ComCall(pivotItems, "Item", i); } catch { }
                    if (pi == null) continue;

                    string rawName = SafeComString(pi, "Name");
                    string rawCap = SafeComString(pi, "Caption");
                    string textToCheck = !string.IsNullOrWhiteSpace(rawCap) ? rawCap : rawName;

                    bool isMatch = false;
                    if (isMonthField)
                    {
                        int y, m;
                        GroupFareWizardEngine.NormalizeFlightYm(textToCheck, null, out y, out m);
                        if (y <= 0 || m <= 0)
                            GroupFareWizardEngine.NormalizeFlightYm(rawName, null, out y, out m);
                        if (y >= 2000 && m >= 1 && m <= 12)
                        {
                            isMatch = reqYmKeys.Contains(y * 100 + m);
                        }
                    }
                    else
                    {
                        DateTime dt;
                        if (GroupFareWizardEngine.TryParseFlexibleDate(textToCheck, out dt) ||
                            GroupFareWizardEngine.TryParseFlexibleDate(rawName, out dt))
                        {
                            if (strictExactDaysOnly && reqDateSet.Count > 0)
                                isMatch = reqDateSet.Contains(dt.Date);
                            else
                                isMatch = reqDateSet.Contains(dt.Date) || reqYmKeys.Contains(dt.Year * 100 + dt.Month);
                        }
                    }

                    if (isMatch) matchCount++;
                    itemMatches.Add(new KeyValuePair<object, bool>(pi, isMatch));
                }

                if (matchCount == 0) return;

                foreach (KeyValuePair<object, bool> kv in itemMatches)
                {
                    if (kv.Value) { try { ComSet(kv.Key, "Visible", true); } catch { } }
                }
                foreach (KeyValuePair<object, bool> kv in itemMatches)
                {
                    if (!kv.Value) { try { ComSet(kv.Key, "Visible", false); } catch { } }
                }
            }
            catch { }
        }

        private static void AttachWorksheetPivotTableIfPresent(object ws, ExcelPivotTargetInfo target, out object matchedPt)
        {
            matchedPt = null;
            if (ws == null || target == null) return;
            try
            {
                object pts = ComCall(ws, "PivotTables");
                if (pts == null) return;

                if (!string.IsNullOrWhiteSpace(target.PivotTableName))
                {
                    try { matchedPt = ComCall(pts, "Item", target.PivotTableName); } catch { }
                }

                if (matchedPt == null)
                {
                    int ptCount = SafeComInt(pts, "Count", 0);
                    if (ptCount >= 1)
                    {
                        matchedPt = ComCall(pts, "Item", 1);
                        if (matchedPt != null)
                        {
                            target.PivotTableName = SafeComString(matchedPt, "Name");
                            target.IsFlatSheetOnly = false;
                            try
                            {
                                object pc = ComCall(matchedPt, "PivotCache");
                                if (pc != null) target.IsOlap = SafeComBool(pc, "OLAP", false);
                            }
                            catch { }
                        }
                    }
                }
            }
            catch { }
        }

        private static bool ResolveTargetComObjects(
            ExcelPivotTargetInfo target,
            bool allowBackgroundOpen,
            out object matchedApp,
            out object matchedWb,
            out object matchedWs,
            out object matchedPt,
            out bool openedTempApp,
            out string errorMsg)
        {
            matchedApp = null;
            matchedWb = null;
            matchedWs = null;
            matchedPt = null;
            openedTempApp = false;
            errorMsg = "";

            // 1. Açık Excel pencerelerinde ara
            List<object> apps = GetRunningExcelApplications();
            foreach (object app in apps)
            {
                try
                {
                    object workbooks = ComGet(app, "Workbooks");
                    int wbCount = SafeComInt(workbooks, "Count", 0);
                    for (int w = 1; w <= wbCount; w++)
                    {
                        object wb = ComGet(workbooks, "Item", w);
                        if (wb == null) continue;

                        string wbName = SafeComString(wb, "Name");
                        string wbFull = SafeComString(wb, "FullName");
                        if (!string.Equals(wbName, target.WorkbookName, StringComparison.OrdinalIgnoreCase) &&
                            (string.IsNullOrWhiteSpace(target.WorkbookFullPath) || !string.Equals(wbFull, target.WorkbookFullPath, StringComparison.OrdinalIgnoreCase)))
                        {
                            continue;
                        }

                        object sheets = ComGet(wb, "Worksheets");
                        object ws = null;
                        try
                        {
                            if (!string.IsNullOrWhiteSpace(target.SheetName))
                                ws = ComGet(sheets, "Item", target.SheetName);
                        }
                        catch { }

                        if (ws == null)
                        {
                            int shCount = SafeComInt(sheets, "Count", 0);
                            if (shCount >= 1) ws = ComGet(sheets, "Item", 1);
                        }

                        if (ws == null) continue;

                        matchedApp = app;
                        matchedWb = wb;
                        matchedWs = ws;

                        AttachWorksheetPivotTableIfPresent(ws, target, out matchedPt);
                        return true;
                    }
                }
                catch { }
            }

            // 2. Açık değilse ve dosya yolu varsa Excel ile aç
            if (allowBackgroundOpen && !string.IsNullOrWhiteSpace(target.WorkbookFullPath) && File.Exists(target.WorkbookFullPath))
            {
                try
                {
                    Type excelType = Type.GetTypeFromProgID("Excel.Application");
                    if (excelType != null)
                    {
                        matchedApp = Activator.CreateInstance(excelType);
                        openedTempApp = true;
                        try { ComSet(matchedApp, "Visible", false); } catch { }
                        try { ComSet(matchedApp, "DisplayAlerts", false); } catch { }

                        object workbooks = ComGet(matchedApp, "Workbooks");
                        matchedWb = ComCall(workbooks, "Open", Path.GetFullPath(target.WorkbookFullPath), 0, true);
                        if (matchedWb != null)
                        {
                            object sheets = ComGet(matchedWb, "Worksheets");
                            try
                            {
                                if (!string.IsNullOrWhiteSpace(target.SheetName) && target.SheetName != "Tüm Sayfalar")
                                    matchedWs = ComGet(sheets, "Item", target.SheetName);
                            }
                            catch { }

                            if (matchedWs == null)
                                matchedWs = ComGet(sheets, "Item", 1);

                            if (matchedWs != null)
                            {
                                AttachWorksheetPivotTableIfPresent(matchedWs, target, out matchedPt);
                            }
                            return true;
                        }
                    }
                }
                catch (Exception ex)
                {
                    errorMsg = "Excel dosyası açılamadı: " + ex.Message;
                    return false;
                }
            }

            errorMsg = "Seçilen Excel çalışma kitabı veya Pivot Tablo açık bulunamadı. Lütfen Excel dosyasının açık olduğundan emin olun ve '🔍 Açık Excel'deki Pivotları Tara' butonuna basın.";
            return false;
        }

        private static List<KeyValuePair<int, List<string>>> ReadWorksheetRangeRows(object ws, object preferredRange)
        {
            List<KeyValuePair<int, List<string>>> rows = new List<KeyValuePair<int, List<string>>>();
            object rng = preferredRange;
            if (rng == null && ws != null)
            {
                try { rng = ComGet(ws, "UsedRange"); } catch { }
            }
            if (rng == null) return rows;

            object valObj = null;
            try { valObj = ComGet(rng, "Value"); } catch { }
            if (valObj == null)
            {
                try { valObj = ComGet(rng, "Value2"); } catch { }
            }
            if (valObj == null) return rows;

            Array arr = valObj as Array;
            if (arr != null && arr.Rank == 2)
            {
                int rLow = arr.GetLowerBound(0);
                int rHigh = arr.GetUpperBound(0);
                int cLow = arr.GetLowerBound(1);
                int cHigh = arr.GetUpperBound(1);

                int rowCounter = 1;
                for (int r = rLow; r <= rHigh; r++)
                {
                    List<string> cells = new List<string>(cHigh - cLow + 1);
                    bool anyNonEmpty = false;
                    for (int c = cLow; c <= cHigh; c++)
                    {
                        object cellVal = arr.GetValue(r, c);
                        string formatted = FormatExcelComCellValue(cellVal);
                        if (!string.IsNullOrEmpty(formatted))
                            anyNonEmpty = true;
                        cells.Add(formatted);
                    }
                    if (anyNonEmpty)
                        rows.Add(new KeyValuePair<int, List<string>>(rowCounter, cells));
                    rowCounter++;
                }
            }
            else
            {
                string single = FormatExcelComCellValue(valObj);
                if (!string.IsNullOrEmpty(single))
                    rows.Add(new KeyValuePair<int, List<string>>(1, new List<string> { single }));
            }

            return rows;
        }

        private static string FormatExcelComCellValue(object cellVal)
        {
            if (cellVal == null) return "";
            if (cellVal is DateTime)
            {
                DateTime dt = (DateTime)cellVal;
                return dt.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
            }
            if (cellVal is double || cellVal is float || cellVal is decimal)
            {
                double d = Convert.ToDouble(cellVal, CultureInfo.InvariantCulture);
                return d.ToString("G15", CultureInfo.InvariantCulture);
            }
            return Convert.ToString(cellVal, CultureInfo.InvariantCulture).Trim();
        }

        /// <summary>
        /// Okunan grid satırları üzerinde kullanıcının tanımladığı "ALAN=Değer1,Değer2" filtrelerini
        /// ve acente talep parkuru filtresini (OLAP veya düz tablolarda da %100 çalışması için) uygular.
        /// </summary>
        public static void ApplyPostExtractionFilters(
            List<KeyValuePair<int, List<string>>> gridRows,
            ExcelPivotTemplate template,
            HashSet<string> routeFilterSet)
        {
            if (gridRows == null || gridRows.Count <= 1 || template == null)
                return;

            // Sütun bazlı filtre kurallarını topla
            List<KeyValuePair<string, HashSet<string>>> colFilters = new List<KeyValuePair<string, HashSet<string>>>();
            foreach (string fSpec in template.FilterSpecs)
            {
                string fName, fVals;
                SplitFilterSpec(fSpec, out fName, out fVals);
                if (!string.IsNullOrWhiteSpace(fName) && !string.IsNullOrWhiteSpace(fVals))
                {
                    colFilters.Add(new KeyValuePair<string, HashSet<string>>(fName, SplitCsvFilterValues(fVals)));
                }
            }
            foreach (string rSpec in template.RowFields)
            {
                string fName, fVals;
                SplitFilterSpec(rSpec, out fName, out fVals);
                if (!string.IsNullOrWhiteSpace(fName) && !string.IsNullOrWhiteSpace(fVals))
                {
                    colFilters.Add(new KeyValuePair<string, HashSet<string>>(fName, SplitCsvFilterValues(fVals)));
                }
            }

            if (colFilters.Count == 0 && (routeFilterSet == null || routeFilterSet.Count == 0))
                return;

            // Başlık satırını bul
            int headerRowIdx = -1;
            Dictionary<int, HashSet<string>> activeColIndexFilters = new Dictionary<int, HashSet<string>>();

            int maxScan = Math.Min(gridRows.Count, 80);
            for (int r = 0; r < maxScan; r++)
            {
                List<string> cells = gridRows[r].Value;
                if (cells == null) continue;

                for (int c = 0; c < cells.Count; c++)
                {
                    string rawHeader = cells[c] ?? "";
                    string cellNorm = NormFieldKey(rawHeader);
                    string leafNorm = NormFieldKey(ExtractLeafToken(rawHeader));
                    if (string.IsNullOrWhiteSpace(cellNorm)) continue;

                    foreach (KeyValuePair<string, HashSet<string>> rule in colFilters)
                    {
                        string[] alts = rule.Key.Split(new char[] { '/', '|' }, StringSplitOptions.RemoveEmptyEntries);
                        foreach (string alt in alts)
                        {
                            string altNorm = NormFieldKey(alt);
                            if (!string.IsNullOrWhiteSpace(altNorm) &&
                                (cellNorm == altNorm ||
                                 leafNorm == altNorm ||
                                 cellNorm.EndsWith(" " + altNorm, StringComparison.OrdinalIgnoreCase) ||
                                 cellNorm.Replace(" ", "") == altNorm.Replace(" ", "") ||
                                 leafNorm.Replace(" ", "") == altNorm.Replace(" ", "")))
                            {
                                headerRowIdx = r;
                                activeColIndexFilters[c] = rule.Value;
                            }
                        }
                    }
                }
                if (headerRowIdx >= 0) break;
            }

            if (headerRowIdx < 0 || activeColIndexFilters.Count == 0)
                return;

            for (int r = gridRows.Count - 1; r > headerRowIdx; r--)
            {
                List<string> cells = gridRows[r].Value;
                bool keep = true;
                foreach (KeyValuePair<int, HashSet<string>> kv in activeColIndexFilters)
                {
                    if (kv.Key >= 0 && kv.Key < cells.Count)
                    {
                        string val = (cells[kv.Key] ?? "").Trim();
                        if (!string.IsNullOrWhiteSpace(val))
                        {
                            string valNorm = NormFieldKey(val);
                            string valNoSpace = valNorm.Replace(" ", "");
                            bool matchAny = kv.Value.Contains(val) ||
                                            kv.Value.Any(a =>
                                            {
                                                string an = NormFieldKey(a);
                                                return an == valNorm || an.Replace(" ", "") == valNoSpace;
                                            });
                            if (!matchAny)
                            {
                                keep = false;
                                break;
                            }
                        }
                    }
                }
                if (!keep)
                    gridRows.RemoveAt(r);
            }
        }

        private static List<KeyValuePair<int, List<string>>> ConvertMetricsBackToGridRows(List<CompanyFlightMetricRow> metrics)
        {
            List<KeyValuePair<int, List<string>>> rows = new List<KeyValuePair<int, List<string>>>();
            rows.Add(new KeyValuePair<int, List<string>>(1, new List<string>
            {
                "MARKET_SEMIROUTE", "FLIGHT_YM", "FLIGHT_YMD", "CAP", "CYCLE", "PAX", "LF", "UNIT_REV"
            }));
            int rIdx = 2;
            foreach (CompanyFlightMetricRow m in metrics)
            {
                rows.Add(new KeyValuePair<int, List<string>>(rIdx++, new List<string>
                {
                    m.MarketSemiRoute ?? "",
                    m.FlightYm ?? "",
                    m.FlightYmd ?? "",
                    m.RawTotalCap.ToString(CultureInfo.InvariantCulture),
                    m.RawCycleCount.ToString(CultureInfo.InvariantCulture),
                    m.SoldPax.ToString(CultureInfo.InvariantCulture),
                    m.LoadFactorPct.ToString(CultureInfo.InvariantCulture),
                    m.UnitRev.ToString(CultureInfo.InvariantCulture)
                }));
            }
            return rows;
        }
    }
}
