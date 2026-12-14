using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace FareWizard
{
    public partial class MainForm : Form
    {
        private Panel _pageFareWizard;

        // Sihirbaz Alt Sekmeleri:
        // 0: Grup Ücreti Çalışma & Analiz Sihirbazı (Semiroute & Roundtrip)
        // 1: Grup Ücretleri Veri Havuzu (Tüm Parkurlar, 6=Seri / G=Hac-Umre / Münferit, Geçmiş vs İleri Tarih, Mil Prorasyonu, Base+YR)
        // 2: Vergiler (USD) Yönetimi (Toplam Ücret ➔ Vergisiz Base+YR)
        // 3: Hat Bazlı Peak Tarihler & Parkur Uçuş Milleri (AirmilesCalculator)
        private int _wizardSubTabIndex = 0;
        private Button _btnWizSubWorkbench;
        private Button _btnWizSubPastFaresPool;
        private Button _btnWizSubTaxes;
        private Button _btnWizSubPeaksAndMiles;
        private Panel _pnlWizSubWorkbench;
        private Panel _pnlWizSubPastFaresPool;
        private Panel _pnlWizSubTaxes;
        private Panel _pnlWizSubPeaksAndMiles;

        // Çalışma Masası Tablo Görünüm Modu (0: Semiroute Bacak Bazlı | 1: Roundtrip Gidiş-Dönüş Özet)
        private int _wizardGridViewMode = 0;
        private Button _btnWizViewSemiRoute;
        private Button _btnWizViewRoundtrip;

        // Veri Havuzları (Bellek + Kalıcı TSV Cache)
        private List<CompanyFlightMetricRow> _wizPastFlights = new List<CompanyFlightMetricRow>();
        private List<CompanyFlightMetricRow> _wizForwardFlights = new List<CompanyFlightMetricRow>();
        private List<PastGivenGroupFareRow> _wizPastGivenFares = new List<PastGivenGroupFareRow>();
        private List<PastGivenGroupFareRow> _wizManualSeriesRefs = new List<PastGivenGroupFareRow>();
        private List<AgencyFareRequestInput> _wizAgencyRequests = new List<AgencyFareRequestInput>();
        private List<FareWizardAnalysisResult> _wizAnalysisResults = new List<FareWizardAnalysisResult>();
        private List<RoundtripFareWizardSummary> _wizRoundtripResults = new List<RoundtripFareWizardSummary>();
        private List<RoutePeakDateRule> _wizPeakRules = new List<RoutePeakDateRule>();
        private List<RouteTaxUsdEntry> _wizTaxEntries = new List<RouteTaxUsdEntry>();
        private string _lastLoadedAgencyRequestFilePath = "";
        private volatile bool _wizardCachesLoaded = false;
        private Task _wizardCacheLoadTask = null;
        private readonly object _wizardCacheLock = new object();

        // Sol Panel Kontrolleri
        private Label _lblWizPastFlightsStatus;
        private Label _lblWizForwardFlightsStatus;
        private Label _lblWizManualRefStatus;
        private CheckBox _chkWizManualRefEnabled;
        private NumericUpDown _numWizManualYoYValue;
        private ComboBox _cmbWizManualYoYMode;
        private bool _suppressManualRefUiEvents = false;
        private Label _lblWizPastGivenStatusBadge;
        private Label _lblWizAgencyReqStatus;
        private TextBox _txtWizQuickRoute;
        private TextBox _txtWizQuickDate;
        private NumericUpDown _numWizQuickPax;
        private TextBox _txtWizQuickAgency;

        // Sağ Panel KPI ve Sonuç Tablosu Kontrolleri
        private Label _lblWizKpiReqCount;
        private Label _lblWizKpiAvgFare;
        private Label _lblWizKpiDisplacedCount;
        private Label _lblWizKpiPoolCount;
        private SplitContainer _splitWizRight;
        private ListView _lvWizardResults;
        private ListView _lvWizardRoundtripResults;
        private RichTextBox _rtbWizardDetailCommentary;

        // 2. Alt Sekme: Grup Ücretleri Havuzu Kontrolleri
        private Label _lblWizPoolSummaryBanner;
        private TextBox _txtWizPoolSearch;
        private ComboBox _cmbWizPoolSourceFilter;
        private ComboBox _cmbWizPoolCategoryFilter;
        private ComboBox _cmbWizPoolPeriodFilter;
        private ListView _lvWizardPastGivenFares;

        // 3. Alt Sekme: Vergiler (USD) Kontrolleri
        private Label _lblWizTaxSummaryBanner;
        private TextBox _txtWizTaxCode;
        private NumericUpDown _numWizTaxUsd;
        private TextBox _txtWizTaxDesc;
        private TextBox _txtWizTaxSearch;
        private ListView _lvWizardTaxes;

        // 4. Alt Sekme: Hat Bazlı Peak Tarihler & Parkur Mil Tablosu Kontrolleri
        private TextBox _txtWizPeakRoute;
        private DateTimePicker _dtpWizPeakStart;
        private DateTimePicker _dtpWizPeakEnd;
        private TextBox _txtWizPeakName;
        private NumericUpDown _numWizPeakPremPct;
        private TextBox _txtWizPeakSearch;
        private ListView _lvWizardPeakRules;
        private TextBox _txtWizMileSimRoutes;
        private NumericUpDown _numWizMileSimTotalFare;
        private Label _lblWizMileSimOutput;
        private TextBox _txtWizMilesSearch;
        private ComboBox _cmbWizMilesHubFilter;
        private ListView _lvWizardRouteMiles;

        private Panel BuildFareWizardTabPage()
        {
            // Hafif kuralları (Peak, Vergi ve Manuel Series Referansları) hemen yükle, büyük uçuş/ücret önbelleklerini ise açılışı hızlandırmak için arka planda yükle
            _wizPeakRules = RouteMileageAndTaxManager.LoadRoutePeakRules();
            _wizTaxEntries = RouteMileageAndTaxManager.LoadRouteTaxesUsd();
            _wizManualSeriesRefs = GroupFareWizardEngine.LoadManualSeriesReferencesFromCache();

            Panel page = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = BrandIce,
                Visible = true
            };

            // Üst Alt-Sekme Seçici Çubuğu (4 Alt Sekme + Hızlı Şablon/Demo Butonları)
            Panel subTabBar = new Panel
            {
                Dock = DockStyle.Top,
                Height = 42,
                BackColor = Color.FromArgb(230, 238, 248),
                Padding = new Padding(10, 5, 10, 5),
                Tag = "SubTabBar"
            };
            subTabBar.Paint += (s, e) =>
            {
                using (Pen p = new Pen(BrandIceBorder, 1f))
                {
                    e.Graphics.DrawLine(p, 0, subTabBar.Height - 1, subTabBar.Width, subTabBar.Height - 1);
                }
            };

            _btnWizSubWorkbench = new Button
            {
                Text = "🧙‍♂️ 1. Ücret Çalışma & Analiz Sihirbazı",
                UseMnemonic = false,
                Location = new Point(10, 5),
                Size = new Size(242, 32),
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            _btnWizSubWorkbench.FlatAppearance.BorderSize = 1;
            _btnWizSubWorkbench.Click += (s, e) => SwitchWizardSubTab(0);

            _btnWizSubPastFaresPool = new Button
            {
                Text = "📚 2. Grup Ücretleri Havuzu (6/G/Münf.)",
                UseMnemonic = false,
                Location = new Point(256, 5),
                Size = new Size(248, 32),
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            _btnWizSubPastFaresPool.FlatAppearance.BorderSize = 1;
            _btnWizSubPastFaresPool.Click += (s, e) => SwitchWizardSubTab(1);

            _btnWizSubTaxes = new Button
            {
                Text = "💰 3. Vergiler (USD ➔ Base+YR)",
                UseMnemonic = false,
                Location = new Point(508, 5),
                Size = new Size(204, 32),
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            _btnWizSubTaxes.FlatAppearance.BorderSize = 1;
            _btnWizSubTaxes.Click += (s, e) => SwitchWizardSubTab(2);

            _btnWizSubPeaksAndMiles = new Button
            {
                Text = "🔥 4. Hat Peak Tarihler & Mil Tablosu",
                UseMnemonic = false,
                Location = new Point(716, 5),
                Size = new Size(236, 32),
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            _btnWizSubPeaksAndMiles.FlatAppearance.BorderSize = 1;
            _btnWizSubPeaksAndMiles.Click += (s, e) => SwitchWizardSubTab(3);

            Button btnDownloadTemplates = new Button
            {
                Text = "📥 Örnek Şablonlar",
                UseMnemonic = false,
                Size = new Size(132, 30),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                ForeColor = BrandNavy,
                Font = new Font("Segoe UI", 7.75f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnDownloadTemplates.FlatAppearance.BorderColor = BrandSky;
            btnDownloadTemplates.FlatAppearance.BorderSize = 1;
            btnDownloadTemplates.Click += BtnDownloadWizardTemplates_Click;
            _toolTip.SetToolTip(btnDownloadTemplates, "Geçmiş uçuş raporu, ileri tarihli uçuş raporu, acente talep listesi ve verilen grup ücretleri için örnek şablon dosyaları oluşturur.");

            Button btnLoadDemoScenario = new Button
            {
                Text = "🧪 Örnek Senaryo (CDG-ESB)",
                UseMnemonic = false,
                Size = new Size(178, 30),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(212, 245, 223),
                ForeColor = Color.FromArgb(14, 98, 45),
                Font = new Font("Segoe UI", 7.75f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnLoadDemoScenario.FlatAppearance.BorderColor = Color.FromArgb(14, 138, 62);
            btnLoadDemoScenario.FlatAppearance.BorderSize = 1;
            btnLoadDemoScenario.Click += BtnLoadWizardDemoScenario_Click;
            _toolTip.SetToolTip(btnLoadDemoScenario, "CDG-ESB (%90 LF, 150 USD birim gelir, 189 koltukta 19 atıl kapasite, 30 PAX acente talebi -> 160 USD karar) örnek senaryosunu tek tıkla yükleyip çalıştırır.");

            Action layoutSubBarRight = () =>
            {
                int rx = subTabBar.ClientSize.Width - 10;
                btnDownloadTemplates.Location = new Point(rx - btnDownloadTemplates.Width, 6);
                btnLoadDemoScenario.Location = new Point(btnDownloadTemplates.Left - btnLoadDemoScenario.Width - 6, 6);
                btnDownloadTemplates.Visible = (btnDownloadTemplates.Left > _btnWizSubPeaksAndMiles.Right + 6);
                btnLoadDemoScenario.Visible = (btnLoadDemoScenario.Left > _btnWizSubPeaksAndMiles.Right + 6);
            };
            subTabBar.Resize += (s, e) => layoutSubBarRight();

            subTabBar.Controls.Add(_btnWizSubWorkbench);
            subTabBar.Controls.Add(_btnWizSubPastFaresPool);
            subTabBar.Controls.Add(_btnWizSubTaxes);
            subTabBar.Controls.Add(_btnWizSubPeaksAndMiles);
            subTabBar.Controls.Add(btnLoadDemoScenario);
            subTabBar.Controls.Add(btnDownloadTemplates);
            layoutSubBarRight();

            Panel subPagesHost = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = BrandIce
            };

            _pnlWizSubWorkbench = BuildWizardWorkbenchPanel();
            _pnlWizSubPastFaresPool = BuildWizardPastFaresPoolPanel();
            _pnlWizSubTaxes = BuildWizardTaxesPanel();
            _pnlWizSubPeaksAndMiles = BuildWizardPeaksAndMilesPanel();

            subPagesHost.Controls.Add(_pnlWizSubWorkbench);
            subPagesHost.Controls.Add(_pnlWizSubPastFaresPool);
            subPagesHost.Controls.Add(_pnlWizSubTaxes);
            subPagesHost.Controls.Add(_pnlWizSubPeaksAndMiles);

            Panel footer = CreateRuleFooter(
                "🧙‍♂️ FARE WIZARD: Hat Bazlı Peak Koruması  •  Semiroute & Roundtrip Öneri  •  Talep Excel'i Base+YR Doldurma  •  Word (.docx) & PDF Rapor  •  6=Seri / G=Hac-Umre / Münferit  •  Mil Prorasyonu & Vergi (USD)");

            page.Controls.Add(subPagesHost);
            page.Controls.Add(subTabBar);
            page.Controls.Add(footer);

            SwitchWizardSubTab(0);
            RefreshWizardDataStatusLabels();
            RefreshWizardTaxesListView();
            RefreshWizardPeakRulesListView();
            RefreshWizardRouteMilesListView();

            // Büyük veri önbelleklerini UI açılışını bekletmemek için arka planda yükle
            LoadWizardCachesAsync();

            return page;
        }

        private void LoadWizardCachesAsync()
        {
            EnsureWizardCachesLoadStarted();
        }

        private Task EnsureWizardCachesLoadStarted()
        {
            if (_wizardCachesLoaded)
                return Task.FromResult(true);

            lock (_wizardCacheLock)
            {
                if (_wizardCachesLoaded)
                    return Task.FromResult(true);

                if (_wizardCacheLoadTask == null)
                {
                    _wizardCacheLoadTask = Task.Run(() =>
                    {
                        try
                        {
                            var past = GroupFareWizardEngine.LoadCompanyMetricsFromCache(GroupFareWizardEngine.PastFlightsCacheFilePath, "PAST", 189);
                            var fw = GroupFareWizardEngine.LoadCompanyMetricsFromCache(GroupFareWizardEngine.ForwardFlightsCacheFilePath, "FORWARD", 189);
                            var given = GroupFareWizardEngine.LoadPastGivenFaresFromCache();

                            lock (_wizardCacheLock)
                            {
                                if (_wizPastFlights == null || _wizPastFlights.Count == 0)
                                    _wizPastFlights = past ?? new List<CompanyFlightMetricRow>();
                                if (_wizForwardFlights == null || _wizForwardFlights.Count == 0)
                                    _wizForwardFlights = fw ?? new List<CompanyFlightMetricRow>();
                                if (_wizPastGivenFares == null || _wizPastGivenFares.Count == 0)
                                    _wizPastGivenFares = given ?? new List<PastGivenGroupFareRow>();

                                _wizardCachesLoaded = true;
                            }

                            if (this.IsDisposed) return;
                            Action applyToUi = () =>
                            {
                                if (this.IsDisposed) return;
                                RefreshWizardDataStatusLabels();
                                if (_wizardSubTabIndex == 1)
                                    RefreshPastGivenFaresPoolListView();
                            };

                            if (this.IsHandleCreated)
                            {
                                try { this.BeginInvoke(applyToUi); } catch { }
                            }
                            else
                            {
                                this.HandleCreated += (s, e) =>
                                {
                                    try { this.BeginInvoke(applyToUi); } catch { }
                                };
                            }
                        }
                        catch
                        {
                            _wizardCachesLoaded = true;
                        }
                    });
                }
                return _wizardCacheLoadTask;
            }
        }

        private void EnsureWizardCachesLoadedSync()
        {
            if (_wizardCachesLoaded) return;
            try
            {
                Task t = EnsureWizardCachesLoadStarted();
                if (t != null && !t.IsCompleted)
                    t.Wait();
            }
            catch { }
        }

        private void SwitchWizardSubTab(int index)
        {
            _wizardSubTabIndex = index;
            if (_pnlWizSubWorkbench != null) _pnlWizSubWorkbench.Visible = (index == 0);
            if (_pnlWizSubPastFaresPool != null) _pnlWizSubPastFaresPool.Visible = (index == 1);
            if (_pnlWizSubTaxes != null) _pnlWizSubTaxes.Visible = (index == 2);
            if (_pnlWizSubPeaksAndMiles != null) _pnlWizSubPeaksAndMiles.Visible = (index == 3);

            Button[] btns = new Button[] { _btnWizSubWorkbench, _btnWizSubPastFaresPool, _btnWizSubTaxes, _btnWizSubPeaksAndMiles };
            for (int i = 0; i < btns.Length; i++)
            {
                if (btns[i] != null)
                {
                    bool active = (i == index);
                    bool isDark = _config != null && _config.DarkMode;
                    btns[i].BackColor = active ? BrandNavy : (isDark ? DarkBgCard : Color.White);
                    btns[i].ForeColor = active ? Color.White : (isDark ? DarkTextPrimary : BrandNavy);
                    btns[i].FlatAppearance.BorderColor = active ? BrandSky : (isDark ? DarkBorder : BrandIceBorder);
                }
            }

            if (index == 1)
            {
                RefreshPastGivenFaresPoolListView();
            }
            else if (index == 2)
            {
                RefreshWizardTaxesListView();
            }
            else if (index == 3)
            {
                RefreshWizardPeakRulesListView();
                RefreshWizardRouteMilesListView();
            }
        }

        private void SwitchWizardGridViewMode(int mode)
        {
            _wizardGridViewMode = mode;
            if (_lvWizardResults != null) _lvWizardResults.Visible = (mode == 0);
            if (_lvWizardRoundtripResults != null) _lvWizardRoundtripResults.Visible = (mode == 1);

            if (_btnWizViewRoundtrip != null)
            {
                _btnWizViewRoundtrip.BackColor = (mode == 1) ? BrandNavy : Color.White;
                _btnWizViewRoundtrip.ForeColor = (mode == 1) ? Color.White : BrandNavy;
            }
            if (_btnWizViewSemiRoute != null)
            {
                _btnWizViewSemiRoute.BackColor = (mode == 0) ? Color.FromArgb(14, 116, 144) : Color.White;
                _btnWizViewSemiRoute.ForeColor = (mode == 0) ? Color.White : BrandNavy;
            }

            if (mode == 1 && _lvWizardRoundtripResults != null && _lvWizardRoundtripResults.Items.Count > 0)
            {
                if (_lvWizardRoundtripResults.SelectedItems.Count == 0)
                    _lvWizardRoundtripResults.Items[0].Selected = true;
                else
                    LvWizardRoundtripResults_SelectedIndexChanged(_lvWizardRoundtripResults, EventArgs.Empty);
            }
            else if (mode == 0 && _lvWizardResults != null && _lvWizardResults.Items.Count > 0)
            {
                if (_lvWizardResults.SelectedItems.Count == 0)
                    _lvWizardResults.Items[0].Selected = true;
                else
                    LvWizardResults_SelectedIndexChanged(_lvWizardResults, EventArgs.Empty);
            }
        }

        // =====================================================================
        // ALT SEKME 1: ÜCRET ÇALIŞMA VE YIELD MANAGEMENT ANALİZ MASASI
        // =====================================================================
        private Panel BuildWizardWorkbenchPanel()
        {
            Panel mainBody = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(12, 10, 12, 8),
                BackColor = BrandIce
            };

            Panel leftColumn = new Panel
            {
                Dock = DockStyle.Left,
                Width = 384,
                AutoScroll = true,
                BackColor = Color.Transparent
            };

            // -----------------------------------------------------------------
            // KART 1: ŞİRKET UÇUŞ VERİLERİ (GEÇMİŞ & İLERİ TARİHLİ RAPORLAR)
            // -----------------------------------------------------------------
            Panel cardCompanyData = CreateStyledCard(DockStyle.Top, 174);
            AddCardHeaderWithAction(cardCompanyData, "1. ŞİRKET UÇUŞ RAPORLARI (LF & UNIT_REV)", true,
                "🗑 Sıfırla", (s, e) => ClearWizardCompanyDataPools());

            Label lblPastTitle = new Label
            {
                Text = "📊 1A. Geçmiş Yıllar Gerçekleşmiş Uçuş Raporu:",
                UseMnemonic = false,
                Location = new Point(12, 34),
                AutoSize = true,
                Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                ForeColor = BrandNavy
            };
            cardCompanyData.Controls.Add(lblPastTitle);

            Button btnLoadPast = new Button
            {
                Text = "📂 Dosya Yükle",
                UseMnemonic = false,
                Location = new Point(12, 51),
                Size = new Size(120, 26),
                BackColor = BrandNavy,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 7.85f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnLoadPast.FlatAppearance.BorderSize = 0;
            btnLoadPast.Click += (s, e) => LoadWizardCompanyReportDialog(false, false);

            Button btnAppendPast = CreateUtilityButton("➕ Ekle", 136, 51, 62);
            btnAppendPast.Height = 26;
            btnAppendPast.Click += (s, e) => LoadWizardCompanyReportDialog(false, true);

            Button btnPivotPast = new Button
            {
                Text = "⚡ Pivot Otomatik Çek",
                UseMnemonic = false,
                Location = new Point(202, 51),
                Size = new Size(156, 26),
                BackColor = Color.FromArgb(124, 58, 237),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 7.85f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnPivotPast.FlatAppearance.BorderSize = 0;
            btnPivotPast.Click += (s, e) => ShowExcelPivotAutomatorDialog(false);
            _toolTip.SetToolTip(btnPivotPast, "Açık olan veya seçeceğiniz Excel'deki Pivot Tabloyu istediğiniz Filtre, Satır, Sütun ve Değer şablonuna göre otomatik düzenleyip Geçmiş Veri olarak çeker.");

            _lblWizPastFlightsStatus = new Label
            {
                Text = "⚪ Henüz geçmiş uçuş raporu yüklenmedi",
                UseMnemonic = false,
                Location = new Point(12, 80),
                Size = new Size(346, 15),
                Font = new Font("Segoe UI", 7.5f, FontStyle.Bold),
                ForeColor = BrandTextMuted
            };

            Label lblFwTitle = new Label
            {
                Text = "📈 1B. İleri Tarihli Uçuşlar Raporu (Güncel LF & UNIT_REV):",
                UseMnemonic = false,
                Location = new Point(12, 99),
                AutoSize = true,
                Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                ForeColor = BrandNavy
            };

            Button btnLoadFw = new Button
            {
                Text = "📂 Dosya Yükle",
                UseMnemonic = false,
                Location = new Point(12, 116),
                Size = new Size(120, 26),
                BackColor = Color.FromArgb(14, 116, 144),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 7.85f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnLoadFw.FlatAppearance.BorderSize = 0;
            btnLoadFw.Click += (s, e) => LoadWizardCompanyReportDialog(true, false);

            Button btnAppendFw = CreateUtilityButton("➕ Ekle", 136, 116, 62);
            btnAppendFw.Height = 26;
            btnAppendFw.Click += (s, e) => LoadWizardCompanyReportDialog(true, true);

            Button btnPivotFw = new Button
            {
                Text = "⚡ Pivot Otomatik Çek",
                UseMnemonic = false,
                Location = new Point(202, 116),
                Size = new Size(156, 26),
                BackColor = Color.FromArgb(124, 58, 237),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 7.85f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnPivotFw.FlatAppearance.BorderSize = 0;
            btnPivotFw.Click += (s, e) => ShowExcelPivotAutomatorDialog(true);
            _toolTip.SetToolTip(btnPivotFw, "Açık olan veya seçeceğiniz Excel'deki Pivot Tabloyu istediğiniz Filtre, Satır, Sütun ve Değer şablonuna göre otomatik düzenleyip İleri Tarihli Veri olarak çeker.");

            _lblWizForwardFlightsStatus = new Label
            {
                Text = "⚪ Henüz ileri tarihli uçuş raporu yüklenmedi",
                UseMnemonic = false,
                Location = new Point(12, 146),
                Size = new Size(346, 15),
                Font = new Font("Segoe UI", 7.5f, FontStyle.Bold),
                ForeColor = BrandTextMuted
            };

            cardCompanyData.Controls.Add(btnLoadPast);
            cardCompanyData.Controls.Add(btnAppendPast);
            cardCompanyData.Controls.Add(btnPivotPast);
            cardCompanyData.Controls.Add(_lblWizPastFlightsStatus);
            cardCompanyData.Controls.Add(lblFwTitle);
            cardCompanyData.Controls.Add(btnLoadFw);
            cardCompanyData.Controls.Add(btnAppendFw);
            cardCompanyData.Controls.Add(btnPivotFw);
            cardCompanyData.Controls.Add(_lblWizForwardFlightsStatus);

            Panel spacer1 = new Panel { Dock = DockStyle.Top, Height = 5, BackColor = Color.Transparent };

            // -----------------------------------------------------------------
            // KART 1C: ESKİ TALEPLER (PUSULA SERIES EXCEL — MANUEL ANA REFERANS)
            // -----------------------------------------------------------------
            Panel cardManualRef = CreateStyledCard(DockStyle.Top, 102);
            AddCardHeaderWithAction(cardManualRef, "⭐ ESKİ TALEPLER (SERIES REF)", false,
                "📋 2. Sekme", (s, e) => OpenManualSeriesInPoolTab());

            Button btnUploadManualSeries = new Button
            {
                Text = "⭐ Series Excel Yükle",
                UseMnemonic = false,
                Location = new Point(12, 35),
                Size = new Size(154, 26),
                BackColor = Color.FromArgb(180, 110, 0),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnUploadManualSeries.FlatAppearance.BorderSize = 0;
            btnUploadManualSeries.Click += (s, e) => LoadManualSeriesReferenceDialog(false);
            _toolTip.SetToolTip(btnUploadManualSeries, "Pusula Series formatındaki eski talep Excel'ini yükler. Base+YR sütunundaki toplam vergisiz ücret segmentlere mil oranıyla dağıtılır ve yeni tekliflerde ana referans alınır.");

            Button btnAppendManualSeries = CreateUtilityButton("➕ Ekle", 170, 35, 58);
            btnAppendManualSeries.Height = 26;
            btnAppendManualSeries.Click += (s, e) => LoadManualSeriesReferenceDialog(true);
            _toolTip.SetToolTip(btnAppendManualSeries, "Mevcut manuel Series referans listesine ek Excel dosyaları ilave eder.");

            _lblWizManualRefStatus = new Label
            {
                Text = "⚪ 0 kayıt",
                UseMnemonic = false,
                Location = new Point(232, 40),
                Size = new Size(124, 16),
                Font = new Font("Segoe UI", 7.35f, FontStyle.Bold),
                ForeColor = BrandTextMuted
            };

            _suppressManualRefUiEvents = true;
            _chkWizManualRefEnabled = new CheckBox
            {
                Text = "Referans Baz Al",
                Checked = _config != null ? _config.ManualRefAnchorEnabled : true,
                Location = new Point(12, 68),
                Size = new Size(108, 22),
                Font = new Font("Segoe UI", 7.75f, FontStyle.Bold),
                ForeColor = BrandNavy
            };
            _chkWizManualRefEnabled.CheckedChanged += (s, e) => OnManualRefSettingsChanged();
            _toolTip.SetToolTip(_chkWizManualRefEnabled, "Aktifken geçen yıl aynı parkur/dönemde verilen manuel Series ücret kademeleri (örn. 350-400$) ana referans alınır.");

            Label lblYoY = new Label
            {
                Text = "Yıllık Artış:",
                UseMnemonic = false,
                Location = new Point(122, 71),
                AutoSize = true,
                Font = new Font("Segoe UI", 7.65f, FontStyle.Bold),
                ForeColor = BrandNavy
            };

            decimal initYoYVal = _config != null ? (decimal)Math.Max(-50.0, Math.Min(500.0, _config.ManualRefYoYIncreaseValue)) : 3m;
            _numWizManualYoYValue = new NumericUpDown
            {
                Location = new Point(188, 68),
                Size = new Size(50, 22),
                Minimum = -50,
                Maximum = 500,
                DecimalPlaces = 0,
                Value = initYoYVal,
                Font = new Font("Segoe UI", 8f, FontStyle.Bold)
            };
            _numWizManualYoYValue.ValueChanged += (s, e) => OnManualRefSettingsChanged();

            _cmbWizManualYoYMode = new ComboBox
            {
                Location = new Point(242, 68),
                Size = new Size(114, 22),
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = new Font("Segoe UI", 7.75f, FontStyle.Bold)
            };
            _cmbWizManualYoYMode.Items.AddRange(new object[] { "% (Yüzde Artış)", "$ (Toplam Artış)" });
            _cmbWizManualYoYMode.SelectedIndex = (_config != null && string.Equals(_config.ManualRefYoYIncreaseMode, "USD", StringComparison.OrdinalIgnoreCase)) ? 1 : 0;
            _cmbWizManualYoYMode.SelectedIndexChanged += (s, e) => OnManualRefSettingsChanged();
            _toolTip.SetToolTip(_cmbWizManualYoYMode, "% seçiliyse geçen yıl ücretine yüzdesel artış uygulanır (örn. +%3).\n$ seçiliyse yolculuk toplamına sabit USD eklenir (örn. +10$ ➔ 350-400$ yerine 360-410$).");
            _suppressManualRefUiEvents = false;

            cardManualRef.Controls.Add(btnUploadManualSeries);
            cardManualRef.Controls.Add(btnAppendManualSeries);
            cardManualRef.Controls.Add(_lblWizManualRefStatus);
            cardManualRef.Controls.Add(_chkWizManualRefEnabled);
            cardManualRef.Controls.Add(lblYoY);
            cardManualRef.Controls.Add(_numWizManualYoYValue);
            cardManualRef.Controls.Add(_cmbWizManualYoYMode);

            Panel spacerManual = new Panel { Dock = DockStyle.Top, Height = 5, BackColor = Color.Transparent };

            // -----------------------------------------------------------------
            // KART 2: ACENTE TALEP EXCEL'İ YÜKLEME & HIZLI TEKİL/ROUNDTRIP SİMÜLASYON
            // -----------------------------------------------------------------
            Panel cardAgencyReq = CreateStyledCard(DockStyle.Top, 214);
            AddCardHeaderWithAction(cardAgencyReq, "2. ACENTE GRUP TALEP EXCEL'İ (PARKUR / PAX / TARİH)", false,
                "🧹 Temizle", (s, e) =>
                {
                    _wizAgencyRequests.Clear();
                    _wizAnalysisResults.Clear();
                    _wizRoundtripResults.Clear();
                    _lastLoadedAgencyRequestFilePath = "";
                    RefreshWizardResultsGrid();
                    RefreshWizardDataStatusLabels();
                });

            Button btnLoadAgencyExcel = new Button
            {
                Text = "📥 3. Acente Talep Excel'i Yükle",
                UseMnemonic = false,
                Location = new Point(12, 35),
                Size = new Size(216, 28),
                BackColor = BrandSky,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnLoadAgencyExcel.FlatAppearance.BorderSize = 0;
            btnLoadAgencyExcel.Click += BtnLoadWizardAgencyExcel_Click;

            Button btnPasteAgency = CreateUtilityButton("📋 Yapıştır (Ctrl+V)", 232, 35, 126);
            btnPasteAgency.Height = 28;
            btnPasteAgency.Click += (s, e) => PasteWizardAgencyRequestsFromClipboard();

            _lblWizAgencyReqStatus = new Label
            {
                Text = "⚪ Henüz acente talep listesi yüklenmedi",
                UseMnemonic = false,
                Location = new Point(12, 67),
                Size = new Size(346, 15),
                Font = new Font("Segoe UI", 7.5f, FontStyle.Bold),
                ForeColor = BrandTextMuted
            };

            // Hızlı Tekil / Roundtrip Parkur / PAX / Tarih Ekleme Kutusu
            Panel pnlQuickSim = new Panel
            {
                Location = new Point(12, 85),
                Size = new Size(346, 121),
                BackColor = Color.FromArgb(242, 247, 253)
            };
            pnlQuickSim.Paint += (s, e) =>
            {
                using (Pen p = new Pen(BrandIceBorder, 1f))
                {
                    e.Graphics.DrawRectangle(p, 0, 0, pnlQuickSim.Width - 1, pnlQuickSim.Height - 1);
                }
            };

            Label lblQuickHdr = new Label
            {
                Text = "⚡ Hızlı Simülasyon (Örn: CDG-ESB veya GYDESB-ESBGYD):",
                UseMnemonic = false,
                Location = new Point(8, 5),
                AutoSize = true,
                Font = new Font("Segoe UI", 7.65f, FontStyle.Bold),
                ForeColor = BrandNavy
            };
            pnlQuickSim.Controls.Add(lblQuickHdr);

            Label lblQR = new Label { Text = "Parkur:", Location = new Point(8, 28), AutoSize = true, Font = new Font("Segoe UI", 7.75f, FontStyle.Bold), ForeColor = BrandNavy };
            _txtWizQuickRoute = new TextBox { Location = new Point(54, 25), Size = new Size(92, 22), Text = "CDGESB-ESBCDG", Font = new Font("Segoe UI", 8f, FontStyle.Bold) };

            Label lblQD = new Label { Text = "Tarih:", Location = new Point(150, 28), AutoSize = true, Font = new Font("Segoe UI", 7.75f, FontStyle.Bold), ForeColor = BrandNavy };
            _txtWizQuickDate = new TextBox { Location = new Point(186, 25), Size = new Size(74, 22), Text = "14.05.2026", Font = new Font("Segoe UI", 8f) };

            Label lblQP = new Label { Text = "PAX:", Location = new Point(263, 28), AutoSize = true, Font = new Font("Segoe UI", 7.75f, FontStyle.Bold), ForeColor = BrandNavy };
            _numWizQuickPax = new NumericUpDown { Location = new Point(292, 25), Size = new Size(46, 22), Minimum = 1, Maximum = 500, Value = 30, Font = new Font("Segoe UI", 8f, FontStyle.Bold) };

            Label lblQA = new Label { Text = "Acente:", Location = new Point(8, 55), AutoSize = true, Font = new Font("Segoe UI", 7.75f, FontStyle.Bold), ForeColor = BrandNavy };
            _txtWizQuickAgency = new TextBox { Location = new Point(54, 52), Size = new Size(162, 22), Text = "EUROJET TRAVEL", Font = new Font("Segoe UI", 8f) };

            Button btnQuickAdd = new Button
            {
                Text = "➕ Ekle & Çalış",
                UseMnemonic = false,
                Location = new Point(222, 51),
                Size = new Size(116, 24),
                BackColor = Color.FromArgb(14, 138, 62),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 7.75f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnQuickAdd.FlatAppearance.BorderSize = 0;
            btnQuickAdd.Click += BtnQuickAddWizardRequest_Click;

            _lblWizPastGivenStatusBadge = new Label
            {
                Text = "📚 Havuz: 0 Kayıt",
                UseMnemonic = false,
                Location = new Point(8, 79),
                Size = new Size(330, 15),
                Font = new Font("Segoe UI", 7.25f, FontStyle.Bold),
                ForeColor = Color.FromArgb(0, 82, 155)
            };

            Button btnGoPool = CreateUtilityButton("📚 Havuz", 8, 96, 106);
            btnGoPool.Height = 21;
            btnGoPool.Click += (s, e) => SwitchWizardSubTab(1);

            Button btnGoTax = CreateUtilityButton("💰 Vergiler ($)", 118, 96, 106);
            btnGoTax.Height = 21;
            btnGoTax.Click += (s, e) => SwitchWizardSubTab(2);

            Button btnGoPeak = CreateUtilityButton("🔥 Peak & Mil", 228, 96, 110);
            btnGoPeak.Height = 21;
            btnGoPeak.Click += (s, e) => SwitchWizardSubTab(3);

            pnlQuickSim.Controls.Add(lblQR);
            pnlQuickSim.Controls.Add(_txtWizQuickRoute);
            pnlQuickSim.Controls.Add(lblQD);
            pnlQuickSim.Controls.Add(_txtWizQuickDate);
            pnlQuickSim.Controls.Add(lblQP);
            pnlQuickSim.Controls.Add(_numWizQuickPax);
            pnlQuickSim.Controls.Add(lblQA);
            pnlQuickSim.Controls.Add(_txtWizQuickAgency);
            pnlQuickSim.Controls.Add(btnQuickAdd);
            pnlQuickSim.Controls.Add(_lblWizPastGivenStatusBadge);
            pnlQuickSim.Controls.Add(btnGoPool);
            pnlQuickSim.Controls.Add(btnGoTax);
            pnlQuickSim.Controls.Add(btnGoPeak);

            cardAgencyReq.Controls.Add(btnLoadAgencyExcel);
            cardAgencyReq.Controls.Add(btnPasteAgency);
            cardAgencyReq.Controls.Add(_lblWizAgencyReqStatus);
            cardAgencyReq.Controls.Add(pnlQuickSim);

            Panel spacer2 = new Panel { Dock = DockStyle.Top, Height = 5, BackColor = Color.Transparent };

            // -----------------------------------------------------------------
            // KART 3: ANALİZ, TALEP LİSTESİ Base+YR DOLDURMA VE WORD / PDF / EXCEL ÇIKTI
            // -----------------------------------------------------------------
            Panel cardWizardActions = CreateStyledCard(DockStyle.Top, 174);
            AddCardHeader(cardWizardActions, "3. ANALİZ, TALEP DOLDURMA & RAPOR ÇIKTILARI", true);

            Button btnRunAnalysis = new Button
            {
                Text = "🧙‍♂️  GRUP ÜCRETİ ÇALIŞMASINI HESAPLA / YENİLE",
                UseMnemonic = false,
                Location = new Point(12, 34),
                Size = new Size(346, 30),
                BackColor = Color.FromArgb(14, 138, 62),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnRunAnalysis.FlatAppearance.BorderSize = 0;
            btnRunAnalysis.Click += (s, e) => RunWizardAnalysis(true);

            Button btnFillRequestBaseYr = new Button
            {
                Text = "📝  TALEP LİSTESİNİ DOLDUR ('Base+YR' SÜTUNUNA İŞLE)",
                UseMnemonic = false,
                Location = new Point(12, 68),
                Size = new Size(346, 28),
                BackColor = Color.FromArgb(0, 108, 168),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnFillRequestBaseYr.FlatAppearance.BorderSize = 0;
            btnFillRequestBaseYr.Click += BtnFillAgencyRequestExcel_Click;
            _toolTip.SetToolTip(btnFillRequestBaseYr, "Yüklenen acente talep Excel/CSV dosyasındaki 'Base+YR' sütununa önerilen grup ücretlerini otomatik yazar ve kaydeder.");

            Button btnExportWord = new Button
            {
                Text = "📄 Word Raporu (.docx)",
                UseMnemonic = false,
                Location = new Point(12, 100),
                Size = new Size(169, 28),
                BackColor = Color.FromArgb(24, 90, 188),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 7.85f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnExportWord.FlatAppearance.BorderSize = 0;
            btnExportWord.Click += BtnExportWizardWord_Click;

            Button btnExportPdf = new Button
            {
                Text = "📕 PDF Raporu (.pdf)",
                UseMnemonic = false,
                Location = new Point(189, 100),
                Size = new Size(169, 28),
                BackColor = Color.FromArgb(180, 28, 44),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 7.85f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnExportPdf.FlatAppearance.BorderSize = 0;
            btnExportPdf.Click += BtnExportWizardPdf_Click;

            Button btnExportExcel = new Button
            {
                Text = "📊 4 Sayfalı Karşılaştırmalı Excel Raporu (.xlsx)",
                UseMnemonic = false,
                Location = new Point(12, 132),
                Size = new Size(346, 28),
                BackColor = BrandNavy,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnExportExcel.FlatAppearance.BorderColor = BrandSky;
            btnExportExcel.FlatAppearance.BorderSize = 1;
            btnExportExcel.Click += BtnExportWizardExcel_Click;

            cardWizardActions.Controls.Add(btnRunAnalysis);
            cardWizardActions.Controls.Add(btnFillRequestBaseYr);
            cardWizardActions.Controls.Add(btnExportWord);
            cardWizardActions.Controls.Add(btnExportPdf);
            cardWizardActions.Controls.Add(btnExportExcel);

            leftColumn.Controls.Add(cardWizardActions);
            leftColumn.Controls.Add(spacer2);
            leftColumn.Controls.Add(cardAgencyReq);
            leftColumn.Controls.Add(spacerManual);
            leftColumn.Controls.Add(cardManualRef);
            leftColumn.Controls.Add(spacer1);
            leftColumn.Controls.Add(cardCompanyData);

            Panel gapMid = new Panel { Dock = DockStyle.Left, Width = 12, BackColor = Color.Transparent };

            // =================================================================
            // SAĞ PANEL: KPI KARTLARI + (SEMIROUTE / ROUNDTRIP) TABLO + DETAYLI YORUM EKRANI
            // =================================================================
            Panel rightColumn = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = Color.Transparent
            };

            TableLayoutPanel kpiRow = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 64,
                ColumnCount = 4,
                RowCount = 1,
                BackColor = Color.Transparent
            };
            kpiRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25f));
            kpiRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25f));
            kpiRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25f));
            kpiRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25f));

            Panel acc1, acc2, acc3, acc4;
            Panel kpi1 = CreateKpiCard(new Padding(0, 0, 6, 0), out acc1, BrandSky);
            kpi1.Controls.Add(new Label { Text = "ÇALIŞILAN ACENTE TALEBİ", Location = new Point(14, 8), AutoSize = true, Font = new Font("Segoe UI", 7.25f, FontStyle.Bold), ForeColor = BrandTextMuted });
            _lblWizKpiReqCount = new Label { Text = "0 Sefer (0 RT)", Location = new Point(14, 27), AutoSize = true, Font = new Font("Segoe UI", 11f, FontStyle.Bold), ForeColor = BrandNavy };
            kpi1.Controls.Add(_lblWizKpiReqCount);

            Panel kpi2 = CreateKpiCard(new Padding(6, 0, 6, 0), out acc2, Color.FromArgb(22, 163, 74));
            kpi2.Controls.Add(new Label { Text = "ORT. TOTAL Base+YR (VERGİSİZ)", Location = new Point(14, 8), AutoSize = true, Font = new Font("Segoe UI", 7.25f, FontStyle.Bold), ForeColor = BrandTextMuted });
            _lblWizKpiAvgFare = new Label { Text = "- USD", Location = new Point(14, 27), AutoSize = true, Font = new Font("Segoe UI", 9.5f, FontStyle.Bold), ForeColor = Color.FromArgb(14, 98, 45) };
            kpi2.Controls.Add(_lblWizKpiAvgFare);

            Panel kpi3 = CreateKpiCard(new Padding(6, 0, 6, 0), out acc3, Color.FromArgb(230, 145, 0));
            kpi3.Controls.Add(new Label { Text = "İKAME AŞIMI & PEAK SEFERLER", Location = new Point(14, 8), AutoSize = true, Font = new Font("Segoe UI", 7.25f, FontStyle.Bold), ForeColor = BrandTextMuted });
            _lblWizKpiDisplacedCount = new Label { Text = "0 İkame | 0 Peak", Location = new Point(14, 27), AutoSize = true, Font = new Font("Segoe UI", 10.5f, FontStyle.Bold), ForeColor = Color.FromArgb(180, 95, 0) };
            kpi3.Controls.Add(_lblWizKpiDisplacedCount);

            Panel kpi4 = CreateKpiCard(new Padding(6, 0, 0, 0), out acc4, BrandNavy);
            kpi4.Controls.Add(new Label { Text = "VERİ HAVUZU & KURALLAR", Location = new Point(14, 8), AutoSize = true, Font = new Font("Segoe UI", 7.25f, FontStyle.Bold), ForeColor = BrandTextMuted });
            _lblWizKpiPoolCount = new Label { Text = "0 Uçuş | 0 Ücret", Location = new Point(14, 27), AutoSize = true, Font = new Font("Segoe UI", 10f, FontStyle.Bold), ForeColor = BrandNavy };
            kpi4.Controls.Add(_lblWizKpiPoolCount);

            kpiRow.Controls.Add(kpi1, 0, 0);
            kpiRow.Controls.Add(kpi2, 1, 0);
            kpiRow.Controls.Add(kpi3, 2, 0);
            kpiRow.Controls.Add(kpi4, 3, 0);

            Panel spacerKpi = new Panel { Dock = DockStyle.Top, Height = 8, BackColor = Color.Transparent };

            _splitWizRight = new SplitContainer
            {
                Dock = DockStyle.Fill,
                Orientation = Orientation.Horizontal,
                SplitterDistance = 325,
                SplitterWidth = 6,
                BackColor = Color.Transparent
            };

            // Üst Bölmeli Kart: Total Base+YR (Vergisiz) Önerilen Ücretler & Bacak Bazlı Uçuş Analizi
            Panel cardGrid = CreateStyledCard(DockStyle.Fill, 320);
            AddCardHeaderWithMultiActions(cardGrid,
                "📊 GRUP ÜCRETİ ÇALIŞMA TABLOSU (TOTAL Base+YR — VERGİSİZ)",
                false,
                new KeyValuePair<string, EventHandler>[]
                {
                    new KeyValuePair<string, EventHandler>("🔥 Peak Tarih Gir", (s, e) => SwitchWizardSubTab(3)),
                    new KeyValuePair<string, EventHandler>("📝 Talep Doldur (Base+YR)", BtnFillAgencyRequestExcel_Click),
                    new KeyValuePair<string, EventHandler>("📄 Word", BtnExportWizardWord_Click),
                    new KeyValuePair<string, EventHandler>("📕 PDF", BtnExportWizardPdf_Click),
                    new KeyValuePair<string, EventHandler>("📊 Excel", BtnExportWizardExcel_Click),
                    new KeyValuePair<string, EventHandler>("📋 Kopyala", (s, e) => CopySelectedWizardResultToClipboard())
                });

            // Görünüm Seçici Bar (1. Total Base+YR Önerilen Ücretler vs 2. Bacak Bazlı Uçuş Analizi)
            Panel viewSwitchBar = new Panel
            {
                Dock = DockStyle.Top,
                Height = 34,
                BackColor = Color.FromArgb(238, 244, 252),
                Padding = new Padding(8, 4, 8, 4)
            };

            _btnWizViewRoundtrip = new Button
            {
                Text = "💰 1. Önerilen Total Base+YR (Vergisiz)",
                UseMnemonic = false,
                Location = new Point(8, 4),
                Size = new Size(285, 26),
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            _btnWizViewRoundtrip.FlatAppearance.BorderSize = 1;
            _btnWizViewRoundtrip.FlatAppearance.BorderColor = BrandSky;
            _btnWizViewRoundtrip.Click += (s, e) => SwitchWizardGridViewMode(1);

            _btnWizViewSemiRoute = new Button
            {
                Text = "✈ 2. Bacak Bazlı Uçuş Analizi (LF & Kapasite)",
                UseMnemonic = false,
                Location = new Point(299, 4),
                Size = new Size(290, 26),
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            _btnWizViewSemiRoute.FlatAppearance.BorderSize = 1;
            _btnWizViewSemiRoute.FlatAppearance.BorderColor = BrandSky;
            _btnWizViewSemiRoute.Click += (s, e) => SwitchWizardGridViewMode(0);

            Label lblViewHint = new Label
            {
                Text = "💡 Öneriler bacaklara bölünmeden Total Base+YR (vergisiz) olarak verilir; bacak LF/kapasite detayını 2. görünümden inceleyebilirsiniz.",
                UseMnemonic = false,
                Location = new Point(598, 8),
                AutoSize = true,
                Font = new Font("Segoe UI", 7.5f, FontStyle.Italic),
                ForeColor = BrandTextMuted
            };

            viewSwitchBar.Controls.Add(_btnWizViewRoundtrip);
            viewSwitchBar.Controls.Add(_btnWizViewSemiRoute);
            viewSwitchBar.Controls.Add(lblViewHint);

            // Tablo 2: Bacak Bazlı Uçuş Analizi (LF & Kapasite Detayı + Talep Total Base+YR)
            _lvWizardResults = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                HideSelection = false,
                BorderStyle = BorderStyle.None,
                Visible = false,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Regular)
            };
            _lvWizardResults.Columns.Add("#", 34);
            _lvWizardResults.Columns.Add("Acente / Talep", 125);
            _lvWizardResults.Columns.Add("Bacak Parkuru", 82);
            _lvWizardResults.Columns.Add("Talepteki Tüm Parkurlar", 130);
            _lvWizardResults.Columns.Add("Tarih & Gün (DOW)", 118);
            _lvWizardResults.Columns.Add("Peak Durumu & Bayram Tahmini", 215);
            _lvWizardResults.Columns.Add("PAX", 92);
            _lvWizardResults.Columns.Add("Geçen Sene Gün (LF / Rev / Boş)", 175);
            _lvWizardResults.Columns.Add("Geçen Sene Ay Ort. (YM)", 140);
            _lvWizardResults.Columns.Add("İleri Tarih Güncel", 155);
            _lvWizardResults.Columns.Add("189 Koltuk İkame", 145);
            _lvWizardResults.Columns.Add("Geçmiş Verilen Ücretler (Aynı Gün/Ay)", 215);
            _lvWizardResults.Columns.Add("Geçen Sene Aynı Gün (DOW) Verilen", 225);
            _lvWizardResults.Columns.Add("İleri Tarih Verilenler (Havuz)", 195);
            _lvWizardResults.Columns.Add("Talep TOTAL Base+YR (LOW / HIGH)", 180);
            _lvWizardResults.Columns.Add("Önerilen Ana Base+YR", 130);

            _lvWizardResults.SelectedIndexChanged += LvWizardResults_SelectedIndexChanged;

            // Tablo 1 (Varsayılan): Total Base+YR (Vergisiz) Önerilen Ücretler ListView
            _lvWizardRoundtripResults = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                HideSelection = false,
                BorderStyle = BorderStyle.None,
                Visible = true,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Regular)
            };
            _lvWizardRoundtripResults.Columns.Add("#", 34);
            _lvWizardRoundtripResults.Columns.Add("Talep No", 95);
            _lvWizardRoundtripResults.Columns.Add("Acente Adı", 150);
            _lvWizardRoundtripResults.Columns.Add("Parkur Kodu", 130);
            _lvWizardRoundtripResults.Columns.Add("Tüm Parkurlar (Gidiş ➔ Dönüş)", 180);
            _lvWizardRoundtripResults.Columns.Add("Gidiş Tarihi", 90);
            _lvWizardRoundtripResults.Columns.Add("Dönüş Tarihi", 90);
            _lvWizardRoundtripResults.Columns.Add("PAX", 55);
            _lvWizardRoundtripResults.Columns.Add("Peak / Bayram Durumu", 150);
            _lvWizardRoundtripResults.Columns.Add("ÖNERİLEN TOTAL Base+YR (LOW / HIGH)", 195);
            _lvWizardRoundtripResults.Columns.Add("Önerilen Ana Base+YR", 130);
            _lvWizardRoundtripResults.Columns.Add("Kaynak / Referans", 220);

            _lvWizardRoundtripResults.SelectedIndexChanged += LvWizardRoundtripResults_SelectedIndexChanged;

            Panel gridContainer = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(1, 31, 1, 1),
                BackColor = Color.White
            };
            gridContainer.Controls.Add(_lvWizardRoundtripResults);
            gridContainer.Controls.Add(_lvWizardResults);
            gridContainer.Controls.Add(viewSwitchBar);
            cardGrid.Controls.Add(gridContainer);
            _splitWizRight.Panel1.Controls.Add(cardGrid);

            SwitchWizardGridViewMode(1);

            // Alt Bölmeli Kart: Seçili Talebin 4 Bloklu Kısa Analizi (Total Base+YR Vergisiz)
            Panel cardDetail = CreateStyledCard(DockStyle.Fill, 185);
            AddCardHeader(cardDetail, "🧠 SEÇİLİ TALEP ANALİZİ (TOTAL Base+YR VERGİSİZ • KAPASİTE & DOLULUK • GEÇMİŞ & MANUEL SERIES REFERANSI • PEAK/BAYRAM)", true);

            _rtbWizardDetailCommentary = new RichTextBox
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                BorderStyle = BorderStyle.None,
                BackColor = BrandNavyDark,
                ForeColor = Color.FromArgb(225, 238, 255),
                Font = new Font("Consolas", 9.0f, FontStyle.Regular),
                Text = "🧙‍♂️ Fare Wizard hazır.\n" +
                       "• Sol panelden Geçmiş/İleri Uçuş Raporlarını, Eski Talepler (Pusula Series) Excel'ini ve yeni Acente Taleplerini yükleyin.\n" +
                       "• Öneriler bacaklara bölünmeden doğrudan Total Base+YR (vergisiz) olarak hesaplanır; bacak bazlı LF/kapasite detayını '2. Bacak Bazlı Uçuş Analizi' görünümünden inceleyebilirsiniz.\n" +
                       "• '📝 Talep Listesini Doldur (Base+YR)' ile talep Excel'inin Base+YR sütununu otomatik doldurabilir; Word (.docx), PDF (.pdf) ve Excel (.xlsx) raporu alabilirsiniz."
            };

            Panel detailContainer = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(8, 36, 8, 8),
                BackColor = BrandNavyDark
            };
            detailContainer.Controls.Add(_rtbWizardDetailCommentary);
            cardDetail.Controls.Add(detailContainer);
            _splitWizRight.Panel2.Controls.Add(cardDetail);

            rightColumn.Controls.Add(_splitWizRight);
            rightColumn.Controls.Add(spacerKpi);
            rightColumn.Controls.Add(kpiRow);

            mainBody.Controls.Add(rightColumn);
            mainBody.Controls.Add(gapMid);
            mainBody.Controls.Add(leftColumn);

            return mainBody;
        }

        // =====================================================================
        // ALT SEKME 2: GRUP ÜCRETLERİ HAVUZU (TÜM PARKURLAR + 6/G/MÜNF. + MİL PRORASYONU + VERGİ/BASE+YR)
        // =====================================================================
        private Panel BuildWizardPastFaresPoolPanel()
        {
            Panel panel = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(12, 10, 12, 8),
                BackColor = BrandIce,
                Visible = false
            };

            Panel topCard = CreateStyledCard(DockStyle.Top, 114);
            AddCardHeader(topCard, "📚 GRUP ÜCRETLERİ VERİ HAVUZU (TÜM PARKURLAR • 6=SERİ / G=HAC-UMRE / MÜNFERİT • MİL PRORASYONU • TOPLAM ➔ Base+YR)", true);

            _lblWizPoolSummaryBanner = new Label
            {
                Text = "Havuzdaki her grup talebinin tüm parkurları, sınıfına göre tipi (6=Seri, G=Hac/Umre, Diğer=Münferit), uçuş mili oranına göre prorasyonu ve USD vergisi düşülmüş Base+YR ücreti otomatik hesaplanır.",
                UseMnemonic = false,
                Location = new Point(14, 36),
                Size = new Size(1120, 22),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                ForeColor = BrandNavy
            };

            Button btnUploadManualSeriesTab2 = new Button
            {
                Text = "⭐ Manuel Series Excel Yükle",
                UseMnemonic = false,
                Location = new Point(14, 66),
                Size = new Size(210, 34),
                BackColor = Color.FromArgb(180, 110, 0),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnUploadManualSeriesTab2.FlatAppearance.BorderSize = 0;
            btnUploadManualSeriesTab2.Click += (s, e) => LoadManualSeriesReferenceDialog(true);
            _toolTip.SetToolTip(btnUploadManualSeriesTab2, "Pusula Series formatındaki eski talep Excel'ini yüksek öncelikli Manuel Series Referansı olarak ekler (Base+YR = toplam vergisiz ücret).");

            Button btnClearManualSeriesTab2 = CreateUtilityButton("🗑 Manuel Ref Temizle", 230, 67, 152);
            btnClearManualSeriesTab2.Click += (s, e) => ClearManualSeriesReferences();

            Button btnUploadNewPool = new Button
            {
                Text = "📂 Havuz Excel/CSV Yükle",
                UseMnemonic = false,
                Location = new Point(388, 66),
                Size = new Size(182, 34),
                BackColor = BrandNavy,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnUploadNewPool.FlatAppearance.BorderSize = 0;
            btnUploadNewPool.Click += (s, e) => LoadPastGivenFaresDialog(false);

            Button btnAppendPool = new Button
            {
                Text = "➕ Havuza Ekle",
                UseMnemonic = false,
                Location = new Point(576, 66),
                Size = new Size(122, 34),
                BackColor = BrandSky,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnAppendPool.FlatAppearance.BorderSize = 0;
            btnAppendPool.Click += (s, e) => LoadPastGivenFaresDialog(true);

            Button btnSyncFromAllData = new Button
            {
                Text = "🔄 All Data (TSV) Çek",
                UseMnemonic = false,
                Location = new Point(704, 66),
                Size = new Size(168, 34),
                BackColor = Color.FromArgb(14, 138, 62),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnSyncFromAllData.FlatAppearance.BorderSize = 0;
            btnSyncFromAllData.Click += BtnSyncPastFaresFromAllData_Click;
            _toolTip.SetToolTip(btnSyncFromAllData, "All Data (master_all_data.tsv) içindeki fiyatlandırılmış grup taleplerini mil prorasyonu ve Base+YR hesabı ile genel havuza aktarır.");

            Button btnClearPool = CreateUtilityButton("🗑 Havuzu Temizle", 878, 67, 130);
            btnClearPool.Click += (s, e) =>
            {
                if (MessageBox.Show("Genel grup ücretleri havuzundaki kayıtları temizlemek istiyor musunuz?\n(Yüklediğiniz Manuel Series Referansları korunur.)",
                    "Havuzu Temizle", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    _wizPastGivenFares.Clear();
                    GroupFareWizardEngine.SavePastGivenFaresToCache(_wizPastGivenFares);
                    RefreshPastGivenFaresPoolListView();
                    RefreshWizardDataStatusLabels();
                    if (_wizAgencyRequests.Count > 0)
                        RunWizardAnalysis(false);
                }
            };

            topCard.Controls.Add(_lblWizPoolSummaryBanner);
            topCard.Controls.Add(btnUploadManualSeriesTab2);
            topCard.Controls.Add(btnClearManualSeriesTab2);
            topCard.Controls.Add(btnUploadNewPool);
            topCard.Controls.Add(btnAppendPool);
            topCard.Controls.Add(btnSyncFromAllData);
            topCard.Controls.Add(btnClearPool);

            Panel spacer = new Panel { Dock = DockStyle.Top, Height = 8, BackColor = Color.Transparent };

            Panel gridCard = CreateStyledCard(DockStyle.Fill, 400);
            AddCardHeaderWithAction(gridCard, "📋 YÜKLÜ GRUP ÜCRETLERİ LİSTESİ (⭐ MANUEL SERIES REFERANSLARI & GENEL HAVUZ)", false,
                "🧙‍♂️ Ücret Çalışma Masasına Dön", (s, e) => SwitchWizardSubTab(0));

            Panel filterBar = new Panel
            {
                Dock = DockStyle.Top,
                Height = 36,
                BackColor = Color.FromArgb(245, 248, 252)
            };

            Label lblSearch = new Label
            {
                Text = "🔍 Ara:",
                UseMnemonic = false,
                Location = new Point(12, 9),
                AutoSize = true,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                ForeColor = BrandNavy
            };
            _txtWizPoolSearch = new TextBox
            {
                Location = new Point(58, 6),
                Size = new Size(185, 23),
                Font = new Font("Segoe UI", 8.5f)
            };
            _txtWizPoolSearch.TextChanged += (s, e) => RefreshPastGivenFaresPoolListView();

            Label lblSrcFilter = new Label
            {
                Text = "Kaynak:",
                UseMnemonic = false,
                Location = new Point(254, 9),
                AutoSize = true,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                ForeColor = BrandNavy
            };
            _cmbWizPoolSourceFilter = new ComboBox
            {
                Location = new Point(308, 6),
                Width = 196,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold)
            };
            _cmbWizPoolSourceFilter.Items.AddRange(new object[] { "Tümü (Manuel + Havuz)", "⭐ Manuel Series Referansları", "📚 Sadece Genel Havuz" });
            _cmbWizPoolSourceFilter.SelectedIndex = 0;
            _cmbWizPoolSourceFilter.SelectedIndexChanged += (s, e) => RefreshPastGivenFaresPoolListView();

            Label lblCatFilter = new Label
            {
                Text = "Tip:",
                UseMnemonic = false,
                Location = new Point(514, 9),
                AutoSize = true,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                ForeColor = BrandNavy
            };
            _cmbWizPoolCategoryFilter = new ComboBox
            {
                Location = new Point(544, 6),
                Width = 148,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold)
            };
            _cmbWizPoolCategoryFilter.Items.AddRange(new object[] { "Tümü", "Seri (Sınıf 6)", "Hac/Umre (Sınıf G)", "Münferit (Diğer)" });
            _cmbWizPoolCategoryFilter.SelectedIndex = 0;
            _cmbWizPoolCategoryFilter.SelectedIndexChanged += (s, e) => RefreshPastGivenFaresPoolListView();

            Label lblPerFilter = new Label
            {
                Text = "Dönem:",
                UseMnemonic = false,
                Location = new Point(702, 9),
                AutoSize = true,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                ForeColor = BrandNavy
            };
            _cmbWizPoolPeriodFilter = new ComboBox
            {
                Location = new Point(754, 6),
                Width = 136,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold)
            };
            _cmbWizPoolPeriodFilter.Items.AddRange(new object[] { "Tümü", "Geçmiş Tarihli", "İleri Tarihli" });
            _cmbWizPoolPeriodFilter.SelectedIndex = 0;
            _cmbWizPoolPeriodFilter.SelectedIndexChanged += (s, e) => RefreshPastGivenFaresPoolListView();

            filterBar.Controls.Add(lblSearch);
            filterBar.Controls.Add(_txtWizPoolSearch);
            filterBar.Controls.Add(lblSrcFilter);
            filterBar.Controls.Add(_cmbWizPoolSourceFilter);
            filterBar.Controls.Add(lblCatFilter);
            filterBar.Controls.Add(_cmbWizPoolCategoryFilter);
            filterBar.Controls.Add(lblPerFilter);
            filterBar.Controls.Add(_cmbWizPoolPeriodFilter);

            _lvWizardPastGivenFares = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                HideSelection = false,
                BorderStyle = BorderStyle.None,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Regular)
            };
            _lvWizardPastGivenFares.Columns.Add("Talep No", 105);
            _lvWizardPastGivenFares.Columns.Add("Statü (PC/OD/GO)", 95);
            _lvWizardPastGivenFares.Columns.Add("Acente Adı", 175);
            _lvWizardPastGivenFares.Columns.Add("Bacak Parkuru", 95);
            _lvWizardPastGivenFares.Columns.Add("Talepteki Tüm Parkurlar", 165);
            _lvWizardPastGivenFares.Columns.Add("Grup Tipi (6/G/Münf.)", 115);
            _lvWizardPastGivenFares.Columns.Add("Sınıf", 75);
            _lvWizardPastGivenFares.Columns.Add("Dönem", 90);
            _lvWizardPastGivenFares.Columns.Add("Uçuş Tarihi (YMD)", 100);
            _lvWizardPastGivenFares.Columns.Add("Ay (YM)", 75);
            _lvWizardPastGivenFares.Columns.Add("PAX", 60);
            _lvWizardPastGivenFares.Columns.Add("Toplam Ücret (Brüt)", 120);
            _lvWizardPastGivenFares.Columns.Add("Vergi (USD)", 90);
            _lvWizardPastGivenFares.Columns.Add("Vergisiz Base+YR", 120);
            _lvWizardPastGivenFares.Columns.Add("Döviz", 55);
            _lvWizardPastGivenFares.Columns.Add("Notlar", 180);

            Panel bodyHost = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(1, 31, 1, 1),
                BackColor = Color.White
            };
            bodyHost.Controls.Add(_lvWizardPastGivenFares);
            bodyHost.Controls.Add(filterBar);
            gridCard.Controls.Add(bodyHost);

            panel.Controls.Add(gridCard);
            panel.Controls.Add(spacer);
            panel.Controls.Add(topCard);

            return panel;
        }

        // =====================================================================
        // ALT SEKME 3: VERGİLER (USD) YÖNETİMİ (TOPLAM ÜCRET ➔ Base+YR AYRIŞTIRMA)
        // =====================================================================
        private Panel BuildWizardTaxesPanel()
        {
            Panel panel = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(12, 10, 12, 8),
                BackColor = BrandIce,
                Visible = false
            };

            Panel topCard = CreateStyledCard(DockStyle.Top, 132);
            AddCardHeader(topCard, "💰 HAVALİMANI & PARKUR BAZLI VERGİLER (USD) — HAVUZDAKİ TOPLAM ÜCRETTEN VERGİYİ DÜŞEREK Base+YR HESAPLAMA", true);

            _lblWizTaxSummaryBanner = new Label
            {
                Text = "All Data / Grup Ücretleri Havuzundaki ücretler vergi dahil toplam ücret olduğu için, buraya yüklediğiniz USD vergiler otomatik düşülerek her bacağın vergisiz 'Base+YR' ücreti bulunur. Sihirbaz hem Base+YR hem Vergi Dahil Toplam öneri sunar.",
                UseMnemonic = false,
                Location = new Point(14, 35),
                Size = new Size(1120, 22),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                ForeColor = BrandNavy
            };

            Label lblCode = new Label { Text = "Parkur Kodu (Örn: AMSSAW veya AMS-SAW):", Location = new Point(14, 66), AutoSize = true, Font = new Font("Segoe UI", 8f, FontStyle.Bold), ForeColor = BrandNavy };
            _txtWizTaxCode = new TextBox { Location = new Point(248, 63), Size = new Size(86, 23), Text = "AMS-SAW", CharacterCasing = CharacterCasing.Upper, Font = new Font("Segoe UI", 8.5f, FontStyle.Bold) };

            Label lblUsd = new Label { Text = "Vergi (USD):", Location = new Point(344, 66), AutoSize = true, Font = new Font("Segoe UI", 8f, FontStyle.Bold), ForeColor = BrandNavy };
            _numWizTaxUsd = new NumericUpDown { Location = new Point(420, 63), Size = new Size(74, 23), DecimalPlaces = 2, Minimum = 0, Maximum = 500, Value = 91.1m, Font = new Font("Segoe UI", 8.5f, FontStyle.Bold) };

            Label lblDesc = new Label { Text = "Açıklama:", Location = new Point(504, 66), AutoSize = true, Font = new Font("Segoe UI", 8f, FontStyle.Bold), ForeColor = BrandNavy };
            _txtWizTaxDesc = new TextBox { Location = new Point(566, 63), Size = new Size(220, 23), Text = "Parkur Vergisi (USD)", Font = new Font("Segoe UI", 8.25f) };

            Button btnAddUpdateTax = new Button
            {
                Text = "➕ Vergi Ekle / Güncelle",
                UseMnemonic = false,
                Location = new Point(794, 61),
                Size = new Size(158, 27),
                BackColor = Color.FromArgb(14, 138, 62),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnAddUpdateTax.FlatAppearance.BorderSize = 0;
            btnAddUpdateTax.Click += BtnAddUpdateWizardTax_Click;

            Button btnImportTaxExcel = new Button
            {
                Text = "📂 Vergi Excel/CSV Yükle",
                UseMnemonic = false,
                Location = new Point(14, 95),
                Size = new Size(190, 29),
                BackColor = BrandNavy,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnImportTaxExcel.FlatAppearance.BorderSize = 0;
            btnImportTaxExcel.Click += BtnImportWizardTaxesFile_Click;

            Button btnPasteTaxes = CreateUtilityButton("📋 Panodan Vergi Yapıştır", 210, 95, 175);
            btnPasteTaxes.Height = 29;
            btnPasteTaxes.Click += BtnPasteWizardTaxes_Click;

            Button btnDeleteTax = CreateUtilityButton("🗑 Seçili Vergiyi Sil", 391, 95, 145);
            btnDeleteTax.Height = 29;
            btnDeleteTax.Click += BtnDeleteSelectedWizardTax_Click;

            Button btnResetTaxes = CreateUtilityButton("🔄 Varsayılan Vergileri Yükle", 542, 95, 185);
            btnResetTaxes.Height = 29;
            btnResetTaxes.Click += (s, e) =>
            {
                if (File.Exists(RouteMileageAndTaxManager.RouteTaxesFilePath))
                    File.Delete(RouteMileageAndTaxManager.RouteTaxesFilePath);
                _wizTaxEntries = RouteMileageAndTaxManager.LoadRouteTaxesUsd();
                ApplyTaxAndPeakChangesToWizard();
                RefreshWizardTaxesListView();
            };

            Button btnClearAllTaxes = CreateUtilityButton("🧹 Tümünü Temizle", 733, 95, 135);
            btnClearAllTaxes.Height = 29;
            btnClearAllTaxes.Click += (s, e) =>
            {
                if (MessageBox.Show("Kayıtlı tüm USD vergi satırlarını temizlemek istiyor musunuz?\n(Sonrasında kendi vergi Excel/CSV listenizi yükleyebilirsiniz.)",
                    "Vergi Listesini Temizle", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    _wizTaxEntries.Clear();
                    RouteMileageAndTaxManager.SaveRouteTaxesUsd(_wizTaxEntries);
                    ApplyTaxAndPeakChangesToWizard();
                    RefreshWizardTaxesListView();
                }
            };

            topCard.Controls.Add(_lblWizTaxSummaryBanner);
            topCard.Controls.Add(lblCode);
            topCard.Controls.Add(_txtWizTaxCode);
            topCard.Controls.Add(lblUsd);
            topCard.Controls.Add(_numWizTaxUsd);
            topCard.Controls.Add(lblDesc);
            topCard.Controls.Add(_txtWizTaxDesc);
            topCard.Controls.Add(btnAddUpdateTax);
            topCard.Controls.Add(btnImportTaxExcel);
            topCard.Controls.Add(btnPasteTaxes);
            topCard.Controls.Add(btnDeleteTax);
            topCard.Controls.Add(btnResetTaxes);
            topCard.Controls.Add(btnClearAllTaxes);

            Panel spacer = new Panel { Dock = DockStyle.Top, Height = 8, BackColor = Color.Transparent };

            Panel gridCard = CreateStyledCard(DockStyle.Fill, 400);
            AddCardHeaderWithAction(gridCard, "📋 KAYITLI HAVALİMANI VE PARKUR VERGİLERİ TABLOSU (USD)", false,
                "🧙‍♂️ Ücret Çalışma Masasına Dön", (s, e) => SwitchWizardSubTab(0));

            Panel filterBar = new Panel
            {
                Dock = DockStyle.Top,
                Height = 34,
                BackColor = Color.FromArgb(245, 248, 252)
            };
            filterBar.Controls.Add(new Label { Text = "🔍 Meydan / Parkur Ara:", Location = new Point(12, 8), AutoSize = true, Font = new Font("Segoe UI", 8f, FontStyle.Bold), ForeColor = BrandNavy });
            _txtWizTaxSearch = new TextBox { Location = new Point(160, 5), Size = new Size(220, 22), Font = new Font("Segoe UI", 8.25f) };
            _txtWizTaxSearch.TextChanged += (s, e) => RefreshWizardTaxesListView();
            filterBar.Controls.Add(_txtWizTaxSearch);

            _lvWizardTaxes = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                HideSelection = false,
                BorderStyle = BorderStyle.None,
                Font = new Font("Segoe UI", 8.5f, FontStyle.Regular)
            };
            _lvWizardTaxes.Columns.Add("Meydan / Parkur Kodu", 160);
            _lvWizardTaxes.Columns.Add("Kişi Başı Vergi (USD)", 150);
            _lvWizardTaxes.Columns.Add("Vergi Açıklaması / Kapsamı", 420);
            _lvWizardTaxes.SelectedIndexChanged += (s, e) =>
            {
                if (_lvWizardTaxes.SelectedItems.Count > 0)
                {
                    RouteTaxUsdEntry entry = _lvWizardTaxes.SelectedItems[0].Tag as RouteTaxUsdEntry;
                    if (entry != null)
                    {
                        _txtWizTaxCode.Text = entry.RouteOrAirportCode;
                        _numWizTaxUsd.Value = (decimal)Math.Min(500.0, Math.Max(0.0, entry.TaxUsd));
                        _txtWizTaxDesc.Text = entry.Description;
                    }
                }
            };

            Panel bodyHost = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(1, 31, 1, 1),
                BackColor = Color.White
            };
            bodyHost.Controls.Add(_lvWizardTaxes);
            bodyHost.Controls.Add(filterBar);
            gridCard.Controls.Add(bodyHost);

            panel.Controls.Add(gridCard);
            panel.Controls.Add(spacer);
            panel.Controls.Add(topCard);

            return panel;
        }

        // =====================================================================
        // ALT SEKME 4: HAT BAZLI PEAK TARİHLER & PARKUR UÇUŞ MİLLERİ (AIRMILESCALCULATOR)
        // =====================================================================
        private Panel BuildWizardPeaksAndMilesPanel()
        {
            Panel panel = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(12, 10, 12, 8),
                BackColor = BrandIce,
                Visible = false
            };

            SplitContainer split = new SplitContainer
            {
                Dock = DockStyle.Fill,
                Orientation = Orientation.Vertical,
                SplitterDistance = 560,
                SplitterWidth = 8,
                BackColor = Color.Transparent
            };

            // SOL BÖLME: HAT BAZLI PEAK TARİHLER (2026-2027-2028 Tüm AJet Meydanları & Bayramlar)
            Panel cardPeaks = CreateStyledCard(DockStyle.Fill, 400);
            AddCardHeaderWithAction(cardPeaks, "🔥 1. AJET MEYDANLARI PEAK TARİHLERİ (2026-2028 RAMAZAN, KURBAN, SÖMESTR & TATİLLER)", true,
                "🧙‍♂️ Sihirbaza Dön", (s, e) => SwitchWizardSubTab(0));

            Panel peakInputBox = new Panel
            {
                Dock = DockStyle.Top,
                Height = 132,
                BackColor = Color.FromArgb(245, 248, 252),
                Padding = new Padding(10, 6, 10, 6)
            };

            peakInputBox.Controls.Add(new Label { Text = "Hat / Meydan (Örn: BUD, SAW-BUD, GENEL):", Location = new Point(10, 8), AutoSize = true, Font = new Font("Segoe UI", 8f, FontStyle.Bold), ForeColor = BrandNavy });
            _txtWizPeakRoute = new TextBox { Location = new Point(255, 5), Size = new Size(90, 22), Text = "BUD", CharacterCasing = CharacterCasing.Upper, Font = new Font("Segoe UI", 8.5f, FontStyle.Bold) };
            peakInputBox.Controls.Add(_txtWizPeakRoute);

            peakInputBox.Controls.Add(new Label { Text = "Koruma Primi (%):", Location = new Point(355, 8), AutoSize = true, Font = new Font("Segoe UI", 8f, FontStyle.Bold), ForeColor = BrandNavy });
            _numWizPeakPremPct = new NumericUpDown { Location = new Point(462, 5), Size = new Size(56, 22), Minimum = 0, Maximum = 100, Value = 15, Font = new Font("Segoe UI", 8.25f, FontStyle.Bold) };
            peakInputBox.Controls.Add(_numWizPeakPremPct);

            peakInputBox.Controls.Add(new Label { Text = "Başlangıç:", Location = new Point(10, 36), AutoSize = true, Font = new Font("Segoe UI", 8f, FontStyle.Bold), ForeColor = BrandNavy });
            _dtpWizPeakStart = new DateTimePicker { Location = new Point(74, 33), Size = new Size(105, 22), Format = DateTimePickerFormat.Custom, CustomFormat = "dd.MM.yyyy", Value = new DateTime(2027, 3, 25), Font = new Font("Segoe UI", 8.25f) };
            peakInputBox.Controls.Add(_dtpWizPeakStart);

            peakInputBox.Controls.Add(new Label { Text = "Bitiş:", Location = new Point(188, 36), AutoSize = true, Font = new Font("Segoe UI", 8f, FontStyle.Bold), ForeColor = BrandNavy });
            _dtpWizPeakEnd = new DateTimePicker { Location = new Point(222, 33), Size = new Size(105, 22), Format = DateTimePickerFormat.Custom, CustomFormat = "dd.MM.yyyy", Value = new DateTime(2027, 4, 4), Font = new Font("Segoe UI", 8.25f) };
            peakInputBox.Controls.Add(_dtpWizPeakEnd);

            peakInputBox.Controls.Add(new Label { Text = "Peak Adı:", Location = new Point(334, 36), AutoSize = true, Font = new Font("Segoe UI", 8f, FontStyle.Bold), ForeColor = BrandNavy });
            _txtWizPeakName = new TextBox { Location = new Point(392, 33), Size = new Size(155, 22), Text = "2027 Budapeşte Peak", Font = new Font("Segoe UI", 8.25f) };
            peakInputBox.Controls.Add(_txtWizPeakName);

            Button btnAddPeak = new Button
            {
                Text = "➕ Hat Peak Tarihi Ekle",
                UseMnemonic = false,
                Location = new Point(10, 62),
                Size = new Size(175, 28),
                BackColor = Color.FromArgb(180, 28, 44),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnAddPeak.FlatAppearance.BorderSize = 0;
            btnAddPeak.Click += BtnAddWizardPeakRule_Click;

            Button btnDelPeak = CreateUtilityButton("🗑 Seçili Kuralı Sil", 190, 62, 138);
            btnDelPeak.Height = 28;
            btnDelPeak.Click += BtnDeleteSelectedWizardPeakRule_Click;

            Button btnResetPeaks = CreateUtilityButton("🔄 2026-2028 Tüm AJet Peaklerini Yükle", 333, 62, 214);
            btnResetPeaks.Height = 28;
            btnResetPeaks.Click += (s, e) =>
            {
                if (File.Exists(RouteMileageAndTaxManager.RoutePeaksFilePath))
                    File.Delete(RouteMileageAndTaxManager.RoutePeaksFilePath);
                _wizPeakRules = RouteMileageAndTaxManager.LoadRoutePeakRules();
                ApplyTaxAndPeakChangesToWizard();
                RefreshWizardPeakRulesListView();
            };

            peakInputBox.Controls.Add(btnAddPeak);
            peakInputBox.Controls.Add(btnDelPeak);
            peakInputBox.Controls.Add(btnResetPeaks);

            peakInputBox.Controls.Add(new Label
            {
                Text = "🔍 Peak Ara (Meydan / Bayram / Yıl: Örn RAMAZAN, KURBAN, GENEL, FRA, VKO, JED, 2027):",
                Location = new Point(10, 100),
                AutoSize = true,
                Font = new Font("Segoe UI", 7.8f, FontStyle.Bold),
                ForeColor = BrandNavy
            });
            _txtWizPeakSearch = new TextBox
            {
                Location = new Point(445, 97),
                Size = new Size(102, 22),
                Font = new Font("Segoe UI", 8.25f)
            };
            _txtWizPeakSearch.TextChanged += (s, e) => RefreshWizardPeakRulesListView();
            peakInputBox.Controls.Add(_txtWizPeakSearch);

            _lvWizardPeakRules = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                HideSelection = false,
                BorderStyle = BorderStyle.None,
                Font = new Font("Segoe UI", 8.5f, FontStyle.Regular)
            };
            _lvWizardPeakRules.Columns.Add("Hat / Havalimanı", 115);
            _lvWizardPeakRules.Columns.Add("Tarih Aralığı", 165);
            _lvWizardPeakRules.Columns.Add("Peak / Tatil / Bayram Açıklaması", 215);
            _lvWizardPeakRules.Columns.Add("Koruma Primi", 95);

            Panel peakHost = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(1, 31, 1, 1),
                BackColor = Color.White
            };
            peakHost.Controls.Add(_lvWizardPeakRules);
            peakHost.Controls.Add(peakInputBox);
            cardPeaks.Controls.Add(peakHost);
            split.Panel1.Controls.Add(cardPeaks);

            // SAĞ BÖLME: TÜRKİYE 5 SAATLİK UÇUŞ MİLLERİ (AIRMILESCALCULATOR) & PRORASYON SİMÜLATÖRÜ
            Panel cardMiles = CreateStyledCard(DockStyle.Fill, 400);
            AddCardHeader(cardMiles, "✈ 2. UÇUŞ MİLLERİ (AIRMILESCALCULATOR.COM) & MİL PRORASYON SİMÜLATÖRÜ", true);

            Panel mileSimBox = new Panel
            {
                Dock = DockStyle.Top,
                Height = 108,
                BackColor = Color.FromArgb(242, 247, 253),
                Padding = new Padding(10, 6, 10, 6)
            };

            mileSimBox.Controls.Add(new Label
            {
                Text = "🧮 Bağlantılı Parkur Mil Prorasyon Simülatörü (Örn: MAD-ESB + ESB-GYD):",
                Location = new Point(10, 6),
                AutoSize = true,
                Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                ForeColor = BrandNavy
            });

            mileSimBox.Controls.Add(new Label { Text = "Parkurlar:", Location = new Point(10, 32), AutoSize = true, Font = new Font("Segoe UI", 8f, FontStyle.Bold), ForeColor = BrandNavy });
            _txtWizMileSimRoutes = new TextBox { Location = new Point(74, 29), Size = new Size(165, 22), Text = "MAD-ESB, ESB-GYD", Font = new Font("Segoe UI", 8.25f, FontStyle.Bold) };
            mileSimBox.Controls.Add(_txtWizMileSimRoutes);

            mileSimBox.Controls.Add(new Label { Text = "Toplam Ücret ($):", Location = new Point(246, 32), AutoSize = true, Font = new Font("Segoe UI", 8f, FontStyle.Bold), ForeColor = BrandNavy });
            _numWizMileSimTotalFare = new NumericUpDown { Location = new Point(350, 29), Size = new Size(70, 22), Minimum = 10, Maximum = 5000, Value = 300, Font = new Font("Segoe UI", 8.25f, FontStyle.Bold) };
            mileSimBox.Controls.Add(_numWizMileSimTotalFare);

            Button btnCalcProration = new Button
            {
                Text = "Hesapla",
                UseMnemonic = false,
                Location = new Point(428, 28),
                Size = new Size(88, 24),
                BackColor = BrandNavy,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnCalcProration.FlatAppearance.BorderSize = 0;
            btnCalcProration.Click += (s, e) => UpdateMileageProrationSimulatorLabel();
            mileSimBox.Controls.Add(btnCalcProration);

            _lblWizMileSimOutput = new Label
            {
                Text = "MAD-ESB: 1932 mil (%68.15) ➔ 204.44$  |  ESB-GYD: 903 mil (%31.85) ➔ 95.56$  (Toplam: 2835 mil)",
                UseMnemonic = false,
                Location = new Point(10, 56),
                Size = new Size(560, 20),
                Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                ForeColor = Color.FromArgb(14, 98, 45)
            };
            mileSimBox.Controls.Add(_lblWizMileSimOutput);

            mileSimBox.Controls.Add(new Label { Text = "🔍 Parkur Ara:", Location = new Point(10, 81), AutoSize = true, Font = new Font("Segoe UI", 8f, FontStyle.Bold), ForeColor = BrandNavy });
            _txtWizMilesSearch = new TextBox { Location = new Point(98, 78), Size = new Size(135, 22), Font = new Font("Segoe UI", 8.25f) };
            _txtWizMilesSearch.TextChanged += (s, e) => RefreshWizardRouteMilesListView();
            mileSimBox.Controls.Add(_txtWizMilesSearch);

            mileSimBox.Controls.Add(new Label { Text = "Hub Önceliği:", Location = new Point(242, 81), AutoSize = true, Font = new Font("Segoe UI", 8f, FontStyle.Bold), ForeColor = BrandNavy });
            _cmbWizMilesHubFilter = new ComboBox
            {
                Location = new Point(324, 78),
                Size = new Size(235, 22),
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = new Font("Segoe UI", 8f, FontStyle.Bold)
            };
            _cmbWizMilesHubFilter.Items.AddRange(new object[]
            {
                "Tümü (1.SAW ➔ 2.ESB ➔ 3.AYT Öncelikli)",
                "1. Sadece SAW Çıkış / Varış",
                "2. Sadece ESB Çıkış / Varış",
                "3. Sadece AYT Çıkış / Varış",
                "4. Diğer Hatlar (COV, ADB, TZX...)"
            });
            _cmbWizMilesHubFilter.SelectedIndex = 0;
            _cmbWizMilesHubFilter.SelectedIndexChanged += (s, e) => RefreshWizardRouteMilesListView();
            mileSimBox.Controls.Add(_cmbWizMilesHubFilter);

            _lvWizardRouteMiles = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                HideSelection = false,
                BorderStyle = BorderStyle.None,
                Font = new Font("Segoe UI", 8.5f, FontStyle.Regular)
            };
            _lvWizardRouteMiles.Columns.Add("Parkur (MARKET_SEMIROUTE)", 175);
            _lvWizardRouteMiles.Columns.Add("Uçuş Mili (Statute Miles)", 155);
            _lvWizardRouteMiles.Columns.Add("Mesafe (Kilometre)", 140);
            _lvWizardRouteMiles.Columns.Add("Bölge / Hat Tipi", 160);

            Panel milesHost = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(1, 31, 1, 1),
                BackColor = Color.White
            };
            milesHost.Controls.Add(_lvWizardRouteMiles);
            milesHost.Controls.Add(mileSimBox);
            cardMiles.Controls.Add(milesHost);
            split.Panel2.Controls.Add(cardMiles);

            panel.Controls.Add(split);
            UpdateMileageProrationSimulatorLabel();
            return panel;
        }

        // =====================================================================
        // VERİ YÜKLEME, ANALİZ ÇALIŞTIRMA VE WORD / PDF / EXCEL / TALEP DOLDURMA İŞLEYİCİLERİ
        // =====================================================================
    }
}
