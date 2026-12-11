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
        private async void LoadWizardCompanyReportDialog(bool isForwardReport, bool appendMode)
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Title = isForwardReport
                    ? "İleri Tarihli Uçuşlar Raporunu Seçin (MARKET_SEMIROUTE, FLIGHT_YM, FLIGHT_YMD, LF, UNIT_REV)"
                    : "Geçmiş Yıllar Gerçekleşmiş Uçuş Raporunu Seçin (MARKET_SEMIROUTE, FLIGHT_YM, FLIGHT_YMD, LF, UNIT_REV)";
                ofd.Filter = "Excel ve Veri Dosyaları (*.xlsx;*.csv;*.txt;*.tsv)|*.xlsx;*.csv;*.txt;*.tsv|Tüm Dosyalar (*.*)|*.*";
                ofd.Multiselect = true;

                if (ofd.ShowDialog(this) != DialogResult.OK)
                    return;

                string[] selectedFiles = ofd.FileNames;
                try
                {
                    this.UseWaitCursor = true;
                    if (isForwardReport && _lblWizForwardFlightsStatus != null)
                        _lblWizForwardFlightsStatus.Text = "⏳ İleri tarihli uçuş raporu okunuyor, lütfen bekleyin...";
                    else if (!isForwardReport && _lblWizPastFlightsStatus != null)
                        _lblWizPastFlightsStatus.Text = "⏳ Geçmiş uçuş raporu okunuyor, lütfen bekleyin...";

                    await EnsureWizardCachesLoadStarted();

                    int cap = 189;
                    string tag = isForwardReport ? "FORWARD" : "PAST";
                    List<CompanyFlightMetricRow> loaded = await Task.Run(() =>
                    {
                        List<CompanyFlightMetricRow> list = new List<CompanyFlightMetricRow>();
                        foreach (string file in selectedFiles)
                        {
                            List<CompanyFlightMetricRow> parsed = GroupFareWizardEngine.ParseCompanyFlightReport(file, tag, cap);
                            if (parsed != null && parsed.Count > 0)
                                list.AddRange(parsed);
                        }
                        return list;
                    });

                    if (loaded.Count == 0)
                    {
                        RefreshWizardDataStatusLabels();
                        MessageBox.Show(
                            "Seçilen dosyada geçerli uçuş verisi bulunamadı!\n\nBeklenen sütunlar:\n• MARKET_SEMIROUTE (örn. CDG-ESB)\n• FLIGHT_YM (örn. 202505)\n• FLIGHT_YMD (örn. 20250514 veya 14.05.2025)\n• LF (örn. 0.90 veya 90)\n• UNIT_REV (örn. 150)",
                            "Veri Bulunamadı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    if (isForwardReport)
                    {
                        if (!appendMode || _wizForwardFlights == null)
                            _wizForwardFlights = loaded;
                        else
                            _wizForwardFlights.AddRange(loaded);

                        List<CompanyFlightMetricRow> snapshot = new List<CompanyFlightMetricRow>(_wizForwardFlights);
                        await Task.Run(() => GroupFareWizardEngine.SaveCompanyMetricsToCache(GroupFareWizardEngine.ForwardFlightsCacheFilePath, snapshot));
                    }
                    else
                    {
                        if (!appendMode || _wizPastFlights == null)
                            _wizPastFlights = loaded;
                        else
                            _wizPastFlights.AddRange(loaded);

                        List<CompanyFlightMetricRow> snapshot = new List<CompanyFlightMetricRow>(_wizPastFlights);
                        await Task.Run(() => GroupFareWizardEngine.SaveCompanyMetricsToCache(GroupFareWizardEngine.PastFlightsCacheFilePath, snapshot));
                    }

                    RefreshWizardDataStatusLabels();
                    if (_wizAgencyRequests.Count > 0)
                    {
                        RunWizardAnalysis(false);
                    }
                }
                catch (Exception ex)
                {
                    RefreshWizardDataStatusLabels();
                    MessageBox.Show("Rapor yüklenirken hata oluştu:\n" + ex.Message, "Yükleme Hatası", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                finally
                {
                    this.UseWaitCursor = false;
                }
            }
        }

        private void ClearWizardCompanyDataPools()
        {
            if (MessageBox.Show("Yüklü geçmiş ve ileri tarihli şirket uçuş verisi havuzlarını sıfırlamak istiyor musunuz?",
                "Veri Havuzlarını Sıfırla", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;

            _wizPastFlights.Clear();
            _wizForwardFlights.Clear();
            try
            {
                if (File.Exists(GroupFareWizardEngine.PastFlightsCacheFilePath))
                    File.Delete(GroupFareWizardEngine.PastFlightsCacheFilePath);
                if (File.Exists(GroupFareWizardEngine.ForwardFlightsCacheFilePath))
                    File.Delete(GroupFareWizardEngine.ForwardFlightsCacheFilePath);
            }
            catch { }

            RefreshWizardDataStatusLabels();
            if (_wizAgencyRequests.Count > 0)
                RunWizardAnalysis(false);
        }

        private void BtnLoadWizardAgencyExcel_Click(object sender, EventArgs e)
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Title = "Acente Grup Talep Excel'ini Seçin (Parkur, PAX Sayısı, Tarih)";
                ofd.Filter = "Excel ve CSV Dosyaları (*.xlsx;*.csv;*.txt)|*.xlsx;*.csv;*.txt|Tüm Dosyalar (*.*)|*.*";
                if (ofd.ShowDialog(this) != DialogResult.OK)
                    return;

                LoadWizardAgencyRequestsFromFile(ofd.FileName);
            }
        }

        public async void LoadWizardAgencyRequestsFromFile(string filePath)
        {
            try
            {
                this.UseWaitCursor = true;
                if (_lblWizAgencyReqStatus != null)
                {
                    _lblWizAgencyReqStatus.Text = "⏳ Talep Excel'i okunuyor ve ücret analizi hesaplanıyor...";
                    _lblWizAgencyReqStatus.ForeColor = BrandSky;
                }

                await EnsureWizardCachesLoadStarted();

                List<AgencyFareRequestInput> parsed = await Task.Run(() => GroupFareWizardEngine.ParseAgencyRequestFile(filePath));
                if (parsed == null || parsed.Count == 0)
                {
                    RefreshWizardDataStatusLabels();
                    MessageBox.Show(
                        "Yüklenen acente talep Excel'inde geçerli parkur (örn. CDG-ESB veya CDGESB-ESBCDG), tarih ve PAX satırı bulunamadı.",
                        "Talep Bulunamadı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                _lastLoadedAgencyRequestFilePath = filePath;
                _wizAgencyRequests = parsed;

                int cap = 189;
                List<CompanyFlightMetricRow> pastRef = _wizPastFlights;
                List<CompanyFlightMetricRow> fwRef = _wizForwardFlights;
                List<PastGivenGroupFareRow> givenRef = _wizPastGivenFares;
                List<RoutePeakDateRule> peakRef = _wizPeakRules;
                List<RouteTaxUsdEntry> taxRef = _wizTaxEntries;

                Tuple<List<FareWizardAnalysisResult>, List<RoundtripFareWizardSummary>> analysisPair = await Task.Run(() =>
                {
                    List<FareWizardAnalysisResult> res = GroupFareWizardEngine.AnalyzeRequests(
                        parsed, pastRef, fwRef, givenRef, cap, peakRef, taxRef);
                    List<RoundtripFareWizardSummary> rt = GroupFareWizardEngine.BuildRoundtripSummaries(res);
                    return Tuple.Create(res, rt);
                });

                _wizAnalysisResults = analysisPair.Item1;
                _wizRoundtripResults = analysisPair.Item2;

                RefreshWizardResultsGrid();
                RefreshWizardDataStatusLabels();
            }
            catch (Exception ex)
            {
                RefreshWizardDataStatusLabels();
                MessageBox.Show("Acente talep dosyası okunurken hata:\n" + ex.Message, "Dosya Hatası", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                this.UseWaitCursor = false;
            }
        }

        private void PasteWizardAgencyRequestsFromClipboard()
        {
            EnsureWizardCachesLoadedSync();
            try
            {
                string clip = Clipboard.GetText();
                if (string.IsNullOrWhiteSpace(clip))
                {
                    MessageBox.Show("Panoda yapıştırılacak metin veya Excel tablosu bulunamadı.", "Pano Boş", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                List<AgencyFareRequestInput> parsed = GroupFareWizardEngine.ParseAgencyRequestClipboardText(clip);
                if (parsed == null || parsed.Count == 0)
                {
                    MessageBox.Show("Panodaki veriden geçerli parkur (örn. CDG-ESB), tarih ve PAX ayrıştırılamadı.", "Format Uygun Değil", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                _lastLoadedAgencyRequestFilePath = "";
                _wizAgencyRequests = parsed;
                RefreshWizardDataStatusLabels();
                RunWizardAnalysis(false);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Panodan yapıştırma hatası:\n" + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnQuickAddWizardRequest_Click(object sender, EventArgs e)
        {
            EnsureWizardCachesLoadedSync();
            List<string> routes = GroupFareWizardEngine.ExtractAllSemiRoutesFromText(_txtWizQuickRoute.Text);
            if (routes.Count == 0)
            {
                MessageBox.Show("Lütfen geçerli bir parkur girin (Örn: CDG-ESB, CDGESB-ESBCDG veya MADESB-ESBGYD).", "Parkur Eksik", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string dtRaw = (_txtWizQuickDate.Text ?? "").Trim();
            DateTime parsedDt;
            DateTime? dtNull = null;
            if (GroupFareWizardEngine.TryParseFlexibleDate(dtRaw, out parsedDt))
                dtNull = parsedDt;

            int y, m;
            string ym = GroupFareWizardEngine.NormalizeFlightYm("", dtNull, out y, out m);
            int pax = (int)_numWizQuickPax.Value;
            string agt = (_txtWizQuickAgency.Text ?? "").Trim();
            if (string.IsNullOrWhiteSpace(agt)) agt = "Acente Talebi";

            int nextJourneyId = (_wizAgencyRequests.Count > 0 ? _wizAgencyRequests.Max(x => x.JourneyGroupId) : 0) + 1;
            string fullJourney = string.Join(" ➔ ", routes.ToArray());
            string baseRef = string.Format("SIM-{0:D3}", nextJourneyId);

            for (int i = 0; i < routes.Count; i++)
            {
                int nextRow = _wizAgencyRequests.Count + 1;
                DateTime? legDt = (i > 0 && dtNull.HasValue && routes.Count == 2 && routes[0].Substring(0, 3) == routes[1].Substring(4, 3))
                    ? (DateTime?)dtNull.Value.AddDays(7)
                    : dtNull;
                int ly, lm;
                string legYm = GroupFareWizardEngine.NormalizeFlightYm("", legDt, out ly, out lm);

                _wizAgencyRequests.Add(new AgencyFareRequestInput
                {
                    RowNumber = nextRow,
                    SourceExcelRowIndex = nextJourneyId,
                    JourneyGroupId = nextJourneyId,
                    LegDirection = routes.Count == 1 ? "Tek Yön" : (i == 0 ? "Gidiş" : "Dönüş"),
                    FullJourneyRoutes = fullJourney,
                    RefNo = i == 0 ? baseRef : (baseRef + " (Dönüş)"),
                    AgencyName = agt,
                    MarketSemiRoute = routes[i],
                    FlightDateText = legDt.HasValue ? legDt.Value.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture) : dtRaw,
                    ParsedFlightDate = legDt,
                    FlightYm = legYm,
                    RequestedPax = pax
                });
            }

            RefreshWizardDataStatusLabels();
            RunWizardAnalysis(false);

            if (_lvWizardResults.Items.Count > 0)
            {
                _lvWizardResults.Items[_lvWizardResults.Items.Count - 1].Selected = true;
                _lvWizardResults.EnsureVisible(_lvWizardResults.Items.Count - 1);
            }
        }

        private async void LoadPastGivenFaresDialog(bool appendMode)
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Title = "Verilen Grup Ücretleri Excel / CSV Dosyasını Seçin";
                ofd.Filter = "Excel ve Veri Dosyaları (*.xlsx;*.csv;*.txt;*.tsv)|*.xlsx;*.csv;*.txt;*.tsv|Tüm Dosyalar (*.*)|*.*";
                ofd.Multiselect = true;

                if (ofd.ShowDialog(this) != DialogResult.OK)
                    return;

                string[] selectedFiles = ofd.FileNames;
                try
                {
                    this.UseWaitCursor = true;
                    if (_lblWizPoolSummaryBanner != null)
                        _lblWizPoolSummaryBanner.Text = "⏳ Grup ücretleri dosyası okunuyor ve mil prorasyonu hesaplanıyor, lütfen bekleyin...";

                    await EnsureWizardCachesLoadStarted();

                    List<RouteTaxUsdEntry> taxRef = _wizTaxEntries;
                    List<PastGivenGroupFareRow> loaded = await Task.Run(() =>
                    {
                        List<PastGivenGroupFareRow> list = new List<PastGivenGroupFareRow>();
                        foreach (string file in selectedFiles)
                        {
                            List<PastGivenGroupFareRow> parsed = GroupFareWizardEngine.ParsePastGivenFaresFile(file);
                            if (parsed != null && parsed.Count > 0)
                                list.AddRange(parsed);
                        }
                        if (list.Count > 0)
                            GroupFareWizardEngine.EnrichAndProratePoolFares(list, taxRef);
                        return list;
                    });

                    if (loaded.Count == 0)
                    {
                        RefreshPastGivenFaresPoolListView();
                        MessageBox.Show("Seçilen dosyada geçerli grup ücreti kaydı bulunamadı.", "Kayıt Bulunamadı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    if (!appendMode || _wizPastGivenFares == null)
                        _wizPastGivenFares = loaded;
                    else
                        _wizPastGivenFares.AddRange(loaded);

                    List<PastGivenGroupFareRow> snapshot = new List<PastGivenGroupFareRow>(_wizPastGivenFares);
                    await Task.Run(() => GroupFareWizardEngine.SavePastGivenFaresToCache(snapshot));

                    if (_wizardSubTabIndex == 1)
                        RefreshPastGivenFaresPoolListView();
                    RefreshWizardDataStatusLabels();
                    if (_wizAgencyRequests.Count > 0)
                        RunWizardAnalysis(false);

                    MessageBox.Show(string.Format("{0} adet verilen grup ücreti bacağı (mil prorasyonu, 6/G/Münferit ayrımı ve Base+YR hesabı ile) yüklendi.\nToplam Havuz: {1} kayıt.",
                        loaded.Count, _wizPastGivenFares.Count), "Grup Ücretleri Havuzu Güncellendi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Ücretler yüklenirken hata:\n" + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                finally
                {
                    this.UseWaitCursor = false;
                }
            }
        }

        private async void BtnSyncPastFaresFromAllData_Click(object sender, EventArgs e)
        {
            Button btnSender = sender as Button;
            string origBtnText = btnSender != null ? btnSender.Text : null;
            try
            {
                this.UseWaitCursor = true;
                if (btnSender != null)
                {
                    btnSender.Enabled = false;
                    btnSender.Text = "⏳ All Data'dan Çekiliyor...";
                }
                if (_lblWizPoolSummaryBanner != null)
                {
                    _lblWizPoolSummaryBanner.Text = "⏳ All Data ana veri havuzundan (master_all_data.tsv) tüm ücretler çekiliyor, mil prorasyonu ve Base+YR hesaplanıyor...";
                }

                await EnsureWizardCachesLoadStarted();

                AppConfig cfgRef = _config;
                string selectedMasterPath = GroupFareWizardEngine.GetLocalMasterCacheFilePath();
                if (!File.Exists(selectedMasterPath))
                {
                    using (OpenFileDialog ofd = new OpenFileDialog())
                    {
                        ofd.Title = "All Data TSV Dosyasını (master_all_data.tsv) Seçin";
                        ofd.Filter = "All Data TSV Dosyası (*.tsv)|*.tsv|Tüm Dosyalar (*.*)|*.*";
                        if (cfgRef != null && !string.IsNullOrWhiteSpace(cfgRef.LastAllDataFilePath) && File.Exists(cfgRef.LastAllDataFilePath))
                        {
                            ofd.InitialDirectory = Path.GetDirectoryName(cfgRef.LastAllDataFilePath);
                            ofd.FileName = Path.GetFileName(cfgRef.LastAllDataFilePath);
                        }
                        if (ofd.ShowDialog(this) != DialogResult.OK)
                        {
                            if (_wizardSubTabIndex == 1)
                                RefreshPastGivenFaresPoolListView();
                            return;
                        }
                        selectedMasterPath = ofd.FileName;
                        if (cfgRef != null)
                        {
                            cfgRef.LastAllDataFilePath = selectedMasterPath;
                            cfgRef.Save();
                        }
                    }
                }

                List<PastGivenGroupFareRow> currentPool = _wizPastGivenFares != null
                    ? new List<PastGivenGroupFareRow>(_wizPastGivenFares)
                    : new List<PastGivenGroupFareRow>();

                string pathForTask = selectedMasterPath;
                Tuple<List<PastGivenGroupFareRow>, int, int> syncResult = await Task.Run(() =>
                {
                    List<PastGivenGroupFareRow> fromAllData = GroupFareWizardEngine.ExtractPastGivenFaresFromAllDataPool(cfgRef, pathForTask);
                    if (fromAllData == null || fromAllData.Count == 0)
                        return Tuple.Create(currentPool, 0, 0);

                    Dictionary<string, int> keyToIndex = new Dictionary<string, int>(currentPool.Count + fromAllData.Count, StringComparer.OrdinalIgnoreCase);
                    for (int i = 0; i < currentPool.Count; i++)
                    {
                        PastGivenGroupFareRow r = currentPool[i];
                        if (r == null) continue;
                        string k = (r.RequestNo ?? "") + "|" + (r.MarketSemiRoute ?? "") + "|" + (r.FlightDateText ?? "");
                        keyToIndex[k] = i;
                    }

                    int addedCount = 0;
                    int updatedCount = 0;
                    foreach (PastGivenGroupFareRow item in fromAllData)
                    {
                        string k = (item.RequestNo ?? "") + "|" + (item.MarketSemiRoute ?? "") + "|" + (item.FlightDateText ?? "");
                        int idx;
                        if (keyToIndex.TryGetValue(k, out idx))
                        {
                            currentPool[idx] = item;
                            updatedCount++;
                        }
                        else
                        {
                            keyToIndex[k] = currentPool.Count;
                            currentPool.Add(item);
                            addedCount++;
                        }
                    }

                    GroupFareWizardEngine.SavePastGivenFaresToCache(currentPool);
                    return Tuple.Create(currentPool, addedCount, updatedCount);
                });

                int added = syncResult.Item2;
                int updated = syncResult.Item3;
                if (added == 0 && updated == 0)
                {
                    if (_wizardSubTabIndex == 1)
                        RefreshPastGivenFaresPoolListView();
                    MessageBox.Show(
                        "All Data ana veri havuzunda (master_all_data.tsv) henüz fiyatlandırılmış (TotalAmount > 0) talep bulunamadı veya All Data henüz çekilmedi.",
                        "All Data Bulunamadı", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                _wizPastGivenFares = syncResult.Item1;
                RefreshPastGivenFaresPoolListView();
                RefreshWizardDataStatusLabels();
                if (_wizAgencyRequests.Count > 0)
                    RunWizardAnalysis(false);

                MessageBox.Show(
                    string.Format("All Data havuzundan {0:N0} yeni bacak eklendi, {1:N0} mevcut bacak (tüm parkurlar, mil prorasyonu, 6=Seri/G=Hac-Umre/Münferit ve Base+YR ile) güncellendi!\nToplam Havuz: {2:N0} kayıt.",
                        added, updated, _wizPastGivenFares.Count),
                    "All Data Senkronizasyonu Tamamlandı", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("All Data'dan ücretler çekilirken hata:\n" + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                this.UseWaitCursor = false;
                if (btnSender != null)
                {
                    btnSender.Enabled = true;
                    if (origBtnText != null) btnSender.Text = origBtnText;
                }
            }
        }

        private void BtnDownloadWizardTemplates_Click(object sender, EventArgs e)
        {
            try
            {
                string desktop = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
                string folder = Path.Combine(desktop, "AJet_Ucret_Sihirbazi_Ornek_Sablonlar");
                string p1, p2, p3, p4;
                GroupFareWizardEngine.CreateSampleInputWorkbooks(folder, out p1, out p2, out p3, out p4);
                Process.Start("explorer.exe", folder);
                MessageBox.Show(
                    "4 adet örnek şablon dosyası Masaüstünde 'AJet_Ucret_Sihirbazi_Ornek_Sablonlar' klasörüne oluşturuldu:\n\n" +
                    "1. Ornek_1_Gecmis_Ucus_Verileri_Raporu.csv\n" +
                    "2. Ornek_2_Ileri_Tarihli_Ucus_Raporu.csv\n" +
                    "3. Ornek_3_Acente_Grup_Talep_Listesi.csv\n" +
                    "4. Ornek_4_Gecen_Sene_Verilen_Grup_Ucretleri.csv",
                    "Örnek Şablonlar Hazır", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Şablonlar oluşturulurken hata:\n" + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnLoadWizardDemoScenario_Click(object sender, EventArgs e)
        {
            EnsureWizardCachesLoadedSync();
            try
            {
                string tempDir = Path.Combine(Path.GetTempPath(), "ajet_wiz_demo_" + Guid.NewGuid().ToString("N"));
                string p1, p2, p3, p4;
                GroupFareWizardEngine.CreateSampleInputWorkbooks(tempDir, out p1, out p2, out p3, out p4);

                int cap = 189;
                _wizPastFlights = GroupFareWizardEngine.ParseCompanyFlightReport(p1, "PAST", cap);
                _wizForwardFlights = GroupFareWizardEngine.ParseCompanyFlightReport(p2, "FORWARD", cap);
                _wizAgencyRequests = GroupFareWizardEngine.ParseAgencyRequestFile(p3);
                List<PastGivenGroupFareRow> demoGiven = GroupFareWizardEngine.ParsePastGivenFaresFile(p4);
                if (_wizPastGivenFares.Count == 0)
                    _wizPastGivenFares = demoGiven;

                try { Directory.Delete(tempDir, true); } catch { }

                SwitchWizardSubTab(0);
                RefreshWizardDataStatusLabels();
                RefreshPastGivenFaresPoolListView();
                RunWizardAnalysis(false);

                if (_lvWizardResults.Items.Count > 0)
                {
                    _lvWizardResults.Items[0].Selected = true;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Örnek senaryo yüklenirken hata:\n" + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void RunWizardAnalysis(bool showWarningIfEmpty)
        {
            EnsureWizardCachesLoadedSync();
            if (_wizAgencyRequests == null || _wizAgencyRequests.Count == 0)
            {
                if (showWarningIfEmpty)
                {
                    MessageBox.Show(
                        "Lütfen önce '3. Acente Talep Excel'i Yükle' butonuyla acentenin talep ettiği parkur, PAX ve tarihleri yükleyin veya sol alttaki hızlı simülasyon kutusundan talep ekleyin.",
                        "Acente Talebi Yok", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                return;
            }

            int cap = 189;
            _wizAnalysisResults = GroupFareWizardEngine.AnalyzeRequests(
                _wizAgencyRequests,
                _wizPastFlights,
                _wizForwardFlights,
                _wizPastGivenFares,
                cap,
                _wizPeakRules,
                _wizTaxEntries);

            _wizRoundtripResults = GroupFareWizardEngine.BuildRoundtripSummaries(_wizAnalysisResults);

            RefreshWizardResultsGrid();
            RefreshWizardDataStatusLabels();
        }

        private void ApplyTaxAndPeakChangesToWizard()
        {
            if (_wizPastGivenFares != null && _wizPastGivenFares.Count > 0)
            {
                GroupFareWizardEngine.EnrichAndProratePoolFares(_wizPastGivenFares, _wizTaxEntries);
            }
            if (_wizAgencyRequests != null && _wizAgencyRequests.Count > 0)
            {
                RunWizardAnalysis(false);
            }
            else
            {
                RefreshWizardDataStatusLabels();
            }
        }

        private void RefreshWizardDataStatusLabels()
        {
            if (_lblWizPastFlightsStatus != null)
            {
                int cnt = _wizPastFlights != null ? _wizPastFlights.Count : 0;
                int routes = _wizPastFlights != null ? _wizPastFlights.Select(x => x.MarketSemiRoute).Distinct(StringComparer.OrdinalIgnoreCase).Count() : 0;
                double rawCap, rawCyc;
                int avgPastCap = cnt > 0 ? GroupFareWizardEngine.ComputeRealCapacityFromFlightRows(_wizPastFlights, 189, out rawCap, out rawCyc) : 0;
                _lblWizPastFlightsStatus.Text = cnt > 0
                    ? string.Format("🟢 {0:N0} geçmiş sefer ({1} parkur • CAP/CYCLE: {2} Koltuk)", cnt, routes, avgPastCap)
                    : "⚪ Henüz geçmiş uçuş raporu yüklenmedi";
                _lblWizPastFlightsStatus.ForeColor = cnt > 0 ? Color.FromArgb(14, 98, 45) : BrandTextMuted;
            }

            if (_lblWizForwardFlightsStatus != null)
            {
                int cnt = _wizForwardFlights != null ? _wizForwardFlights.Count : 0;
                int routes = _wizForwardFlights != null ? _wizForwardFlights.Select(x => x.MarketSemiRoute).Distinct(StringComparer.OrdinalIgnoreCase).Count() : 0;
                double rawFwCap, rawFwCyc;
                int avgFwCap = cnt > 0 ? GroupFareWizardEngine.ComputeRealCapacityFromFlightRows(_wizForwardFlights, 189, out rawFwCap, out rawFwCyc) : 0;
                _lblWizForwardFlightsStatus.Text = cnt > 0
                    ? string.Format("🟢 {0:N0} ileri sefer ({1} parkur • Kapasite/Konma: {2} Koltuk)", cnt, routes, avgFwCap)
                    : "⚪ Henüz ileri tarihli uçuş raporu yüklenmedi";
                _lblWizForwardFlightsStatus.ForeColor = cnt > 0 ? Color.FromArgb(14, 98, 45) : BrandTextMuted;
            }

            if (_lblWizAgencyReqStatus != null)
            {
                int cnt = _wizAgencyRequests != null ? _wizAgencyRequests.Count : 0;
                int rtCnt = _wizRoundtripResults != null ? _wizRoundtripResults.Count : 0;
                int totalPax = _wizAgencyRequests != null ? _wizAgencyRequests.Sum(x => x.RequestedPax) : 0;
                _lblWizAgencyReqStatus.Text = cnt > 0
                    ? string.Format("🟢 {0} sefer bacağı ({1} Roundtrip/Grup | {2:N0} PAX)", cnt, rtCnt, totalPax)
                    : "⚪ Henüz acente talep listesi yüklenmedi";
                _lblWizAgencyReqStatus.ForeColor = cnt > 0 ? Color.FromArgb(14, 98, 45) : BrandTextMuted;
            }

            if (_lblWizPastGivenStatusBadge != null)
            {
                int gCnt = _wizPastGivenFares != null ? _wizPastGivenFares.Count : 0;
                int tCnt = _wizTaxEntries != null ? _wizTaxEntries.Count : 0;
                int pCnt = _wizPeakRules != null ? _wizPeakRules.Count : 0;
                _lblWizPastGivenStatusBadge.Text = string.Format("📚 Havuz: {0:N0} Ücret | 💰 {1} Vergi | 🔥 {2} Peak Kuralı", gCnt, tCnt, pCnt);
            }

            // KPI Kartları
            if (_lblWizKpiReqCount != null)
            {
                int rCnt = _wizAnalysisResults != null ? _wizAnalysisResults.Count : 0;
                int rtCnt = _wizRoundtripResults != null ? _wizRoundtripResults.Count : 0;
                int pSum = _wizAnalysisResults != null ? _wizAnalysisResults.Sum(x => x.RequestedPax) : 0;
                _lblWizKpiReqCount.Text = string.Format("{0} Sefer / {1} RT ({2:N0} PAX)", rCnt, rtCnt, pSum);
            }

            if (_lblWizKpiAvgFare != null)
            {
                if (_wizAnalysisResults != null && _wizAnalysisResults.Count > 0)
                {
                    double avgLow = Math.Round(_wizAnalysisResults.Average(x => x.RecommendedLowBaseYr > 0 ? x.RecommendedLowBaseYr : x.PrimaryRecommendedBaseYr), 0, MidpointRounding.AwayFromZero);
                    double avgHigh = Math.Round(_wizAnalysisResults.Average(x => x.RecommendedHighBaseYr > 0 ? x.RecommendedHighBaseYr : (x.Tier2Fare ?? x.PrimaryRecommendedBaseYr)), 0, MidpointRounding.AwayFromZero);
                    string cur = _wizAnalysisResults[0].Currency;
                    _lblWizKpiAvgFare.Text = string.Format(CultureInfo.InvariantCulture, "LOW: {0:0} | HIGH: {1:0} {2}", avgLow, avgHigh, cur);
                }
                else
                {
                    _lblWizKpiAvgFare.Text = "- USD";
                }
            }

            if (_lblWizKpiDisplacedCount != null)
            {
                int dispCount = _wizAnalysisResults != null ? _wizAnalysisResults.Count(x => x.DisplacedRetailSeats > 0) : 0;
                int peakCount = _wizAnalysisResults != null ? _wizAnalysisResults.Count(x => x.IsPeakDate) : 0;
                _lblWizKpiDisplacedCount.Text = string.Format("{0} İkame Sefer | 🔥 {1} Peak", dispCount, peakCount);
            }

            if (_lblWizKpiPoolCount != null)
            {
                int fTotal = (_wizPastFlights != null ? _wizPastFlights.Count : 0) + (_wizForwardFlights != null ? _wizForwardFlights.Count : 0);
                int gTotal = _wizPastGivenFares != null ? _wizPastGivenFares.Count : 0;
                _lblWizKpiPoolCount.Text = string.Format("{0:N0} Uçuş | {1:N0} Ücret", fTotal, gTotal);
            }
        }

        private void RefreshWizardResultsGrid()
        {
            // 1. Semiroute (Bacak Bazlı) Tablo
            if (_lvWizardResults != null)
            {
                _lvWizardResults.BeginUpdate();
                _lvWizardResults.Items.Clear();

                if (_wizAnalysisResults != null)
                {
                    foreach (FareWizardAnalysisResult r in _wizAnalysisResults)
                    {
                        ListViewItem lvi = new ListViewItem(r.RowNumber.ToString(CultureInfo.InvariantCulture));
                        lvi.SubItems.Add(string.IsNullOrWhiteSpace(r.RefNo) ? r.AgencyName : (r.AgencyName + " (" + r.RefNo + ")"));
                        lvi.SubItems.Add(r.MarketSemiRoute);
                        lvi.SubItems.Add(!string.IsNullOrWhiteSpace(r.FullJourneyRoutes) ? r.FullJourneyRoutes : r.MarketSemiRoute);

                        string dateWithDow = (!string.IsNullOrWhiteSpace(r.RequestedDayOfWeekName) && r.RequestedDayOfWeekName != "-")
                            ? string.Format(CultureInfo.InvariantCulture, "{0} ({1})", r.FlightDateText, r.RequestedDayOfWeekName)
                            : r.FlightDateText;
                        lvi.SubItems.Add(dateWithDow);

                        string peakAndPredTxt = r.IsReligiousHolidayRequest && !string.IsNullOrWhiteSpace(r.HolidayMovementPredictionNote)
                            ? r.HolidayMovementPredictionNote
                            : (r.PastCalendarDateWasHolidayWarning
                                ? ("⚠ Geçen Sene Bayramdı | " + r.PeakBadgeText)
                                : r.PeakBadgeText);
                        lvi.SubItems.Add(peakAndPredTxt);
                        lvi.SubItems.Add(string.Format(
                            CultureInfo.InvariantCulture,
                            "{0} PAX (%{1:0} • Kap:{2})",
                            r.RequestedPax, r.CabinBlockSharePct, r.AircraftCapacity));

                        int pCapShow = r.PastRealCapacity > 0 ? r.PastRealCapacity : r.AircraftCapacity;
                        string pastDayTxt = r.HasPastDailyMatch
                            ? string.Format(CultureInfo.InvariantCulture, "%{0:0} LF | {1:0} {2} | {3} Boş (CAP/CYC:{4})",
                                r.PastDailyLfPct, r.PastDailyUnitRev, r.Currency, r.PastDailyIdleSeats, pCapShow)
                            : (r.HasPastDowFlightMatch
                                ? string.Format(CultureInfo.InvariantCulture, "DOW({0}): %{1:0} LF | {2:0} {3} (CAP/CYC:{4})",
                                    r.RequestedDayOfWeekName, r.PastDowFlightLfPct, r.PastDowFlightUnitRev, r.Currency, pCapShow)
                                : "Tam Gün Yok (Ay Bazlı)");
                        lvi.SubItems.Add(pastDayTxt);

                        string pastMonTxt = r.HasPastMonthlyMatch
                            ? string.Format(CultureInfo.InvariantCulture, "%{0:0} LF | {1:0} {2} ({3}s)",
                                r.PastMonthlyAvgLfPct, r.PastMonthlyAvgUnitRev, r.Currency, r.PastMonthlySampleCount)
                            : "-";
                        lvi.SubItems.Add(pastMonTxt);

                        int fwCapShow = r.ForwardRealCapacity > 0 ? r.ForwardRealCapacity : r.AircraftCapacity;
                        string fwDayTxt = r.HasForwardDailyMatch
                            ? string.Format(CultureInfo.InvariantCulture, "%{0:0} LF | {1:0} {2} | {3} Kalan (Kap/Kon:{4})",
                                r.ForwardDailyLfPct, r.ForwardDailyUnitRev, r.Currency, r.ForwardDailyRemainingSeats, fwCapShow)
                            : (r.HasForwardMonthlyMatch
                                ? string.Format(CultureInfo.InvariantCulture, "AyOrt: %{0:0} LF | {1:0} {2} (Kap/Kon:{3})", r.ForwardMonthlyAvgLfPct, r.ForwardMonthlyAvgUnitRev, r.Currency, fwCapShow)
                                : "-");
                        lvi.SubItems.Add(fwDayTxt);

                        string dispTxt = r.DisplacedRetailSeats > 0
                            ? string.Format(CultureInfo.InvariantCulture, "{0} Atıl + {1} İkame Aşım!", r.IdleSeatsUsedByGroup, r.DisplacedRetailSeats)
                            : string.Format(CultureInfo.InvariantCulture, "{0} Boş İçinde (Aşım Yok)", r.ReferenceIdleSeats);
                        lvi.SubItems.Add(dispTxt);

                        lvi.SubItems.Add(r.PastDateGivenFaresSummary);
                        lvi.SubItems.Add(r.PastDowGivenFaresSummary);
                        lvi.SubItems.Add(r.FutureGivenFaresSummary);
                        lvi.SubItems.Add(string.Format(CultureInfo.InvariantCulture, "LOW:{0:0} | HIGH:{1:0} {2}", r.RecommendedLowBaseYr, r.RecommendedHighBaseYr, r.Currency));
                        lvi.SubItems.Add(string.Format(CultureInfo.InvariantCulture, "+{0:0} $", r.RouteTaxUsd));
                        lvi.SubItems.Add(string.Format(CultureInfo.InvariantCulture, "LOW:{0:0} | HIGH:{1:0} {2}", r.RecommendedLowTotalWithTax, r.RecommendedHighTotalWithTax, r.Currency));

                        if (r.RecommendedTierCount == 1 || r.IsPeakDate)
                        {
                            lvi.BackColor = RowErrorBack;
                            lvi.ForeColor = RowErrorFore;
                        }
                        else if (r.DisplacedRetailSeats > 0)
                        {
                            lvi.BackColor = RowSkippedBack;
                            lvi.ForeColor = RowSkippedFore;
                        }
                        else
                        {
                            lvi.BackColor = RowSuccessBack;
                            lvi.ForeColor = RowSuccessFore;
                        }

                        lvi.Tag = r;
                        _lvWizardResults.Items.Add(lvi);
                    }
                }

                _lvWizardResults.EndUpdate();
                if (_lvWizardResults.Items.Count > 0)
                    _lvWizardResults.Items[0].Selected = true;
            }

            // 2. Roundtrip (Gidiş-Dönüş: CDGESB-ESBCDG) Tablo
            if (_lvWizardRoundtripResults != null)
            {
                _lvWizardRoundtripResults.BeginUpdate();
                _lvWizardRoundtripResults.Items.Clear();

                if (_wizRoundtripResults != null)
                {
                    foreach (RoundtripFareWizardSummary rt in _wizRoundtripResults)
                    {
                        ListViewItem lvi = new ListViewItem(rt.JourneyNo.ToString(CultureInfo.InvariantCulture));
                        lvi.SubItems.Add(rt.RefNo);
                        lvi.SubItems.Add(rt.AgencyName);
                        lvi.SubItems.Add(rt.RoundtripRouteCode);
                        lvi.SubItems.Add(rt.FormattedItinerary);
                        lvi.SubItems.Add(rt.OutboundDateText);
                        lvi.SubItems.Add(rt.InboundDateText);
                        lvi.SubItems.Add(rt.PaxCount.ToString(CultureInfo.InvariantCulture));
                        lvi.SubItems.Add(rt.PeakSummary);
                        lvi.SubItems.Add(string.Format(CultureInfo.InvariantCulture, "L:{0:0} / H:{1:0} {2}", rt.OutboundLowBaseYr, rt.OutboundHighBaseYr, rt.Currency));
                        lvi.SubItems.Add(rt.InboundRoute != "-" ? string.Format(CultureInfo.InvariantCulture, "L:{0:0} / H:{1:0} {2}", rt.InboundLowBaseYr, rt.InboundHighBaseYr, rt.Currency) : "-");
                        lvi.SubItems.Add(string.Format(CultureInfo.InvariantCulture, "LOW:{0:0} | HIGH:{1:0} {2}", rt.RoundtripLowBaseYr, rt.RoundtripHighBaseYr, rt.Currency));
                        lvi.SubItems.Add(string.Format(CultureInfo.InvariantCulture, "+{0:0} $", rt.TotalTaxUsd));
                        lvi.SubItems.Add(string.Format(CultureInfo.InvariantCulture, "LOW:{0:0} | HIGH:{1:0} {2}", rt.RoundtripLowTotalWithTax, rt.RoundtripHighTotalWithTax, rt.Currency));

                        if (rt.HasPeakLeg)
                        {
                            lvi.BackColor = RowErrorBack;
                            lvi.ForeColor = RowErrorFore;
                        }
                        else if (rt.LegResults != null && rt.LegResults.Any(x => x.DisplacedRetailSeats > 0))
                        {
                            lvi.BackColor = RowSkippedBack;
                            lvi.ForeColor = RowSkippedFore;
                        }
                        else
                        {
                            lvi.BackColor = RowSuccessBack;
                            lvi.ForeColor = RowSuccessFore;
                        }

                        lvi.Tag = rt;
                        _lvWizardRoundtripResults.Items.Add(lvi);
                    }
                }

                _lvWizardRoundtripResults.EndUpdate();
            }

            if (_btnWizViewSemiRoute != null)
            {
                int sCnt = _wizAnalysisResults != null ? _wizAnalysisResults.Count : 0;
                _btnWizViewSemiRoute.Text = string.Format("✈ 1. Semiroute (Bacak Bazlı) Analiz ({0})", sCnt);
            }
            if (_btnWizViewRoundtrip != null)
            {
                int rtCnt = _wizRoundtripResults != null ? _wizRoundtripResults.Count : 0;
                _btnWizViewRoundtrip.Text = string.Format("🔄 2. Roundtrip (CDGESB-ESBCDG) Önerilen Ücretler ({0})", rtCnt);
            }
        }

        private void LvWizardResults_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (_lvWizardResults == null || _lvWizardResults.SelectedItems.Count == 0 || _rtbWizardDetailCommentary == null)
                return;

            FareWizardAnalysisResult r = _lvWizardResults.SelectedItems[0].Tag as FareWizardAnalysisResult;
            if (r == null) return;

            List<FareWizardAnalysisResult> routeLegs = (_wizAnalysisResults != null && _wizAnalysisResults.Count > 0)
                ? _wizAnalysisResults.Where(x => x != null && string.Equals(x.MarketSemiRoute, r.MarketSemiRoute, StringComparison.OrdinalIgnoreCase)).ToList()
                : new List<FareWizardAnalysisResult> { r };

            StringBuilder sb = new StringBuilder();
            sb.Append(BuildUniqueRouteMonthlyTableText(routeLegs));
            sb.AppendLine();
            sb.Append(BuildRichCommentaryForLegResult(r));
            _rtbWizardDetailCommentary.Text = sb.ToString();
        }

        private void LvWizardRoundtripResults_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (_lvWizardRoundtripResults == null || _lvWizardRoundtripResults.SelectedItems.Count == 0 || _rtbWizardDetailCommentary == null)
                return;

            RoundtripFareWizardSummary rt = _lvWizardRoundtripResults.SelectedItems[0].Tag as RoundtripFareWizardSummary;
            if (rt == null) return;

            StringBuilder sb = new StringBuilder();
            sb.AppendLine("══════════════════════════════════════════════════════════════════════════════════════════════════════════════");
            sb.AppendLine(string.Format(CultureInfo.InvariantCulture,
                " 🔄 ROUNDTRIP / YOLCULUK ÖZETİ: {0} ({1})  |  ACENTE: {2}  |  {3} PAX",
                rt.RoundtripRouteCode, rt.FormattedItinerary, rt.AgencyName, rt.PaxCount));
            sb.AppendLine("══════════════════════════════════════════════════════════════════════════════════════════════════════════════");
            sb.AppendLine(string.Format(CultureInfo.InvariantCulture,
                " 🎯 ROUNDTRIP ÖNERİLEN Base+YR (VERGİSİZ) :  LOW: {0:0} {2}  |  HIGH: {1:0} {2}   (Gidiş L/H: {3:0}/{4:0} + Dönüş L/H: {5:0}/{6:0})",
                rt.RoundtripLowBaseYr, rt.RoundtripHighBaseYr, rt.Currency, rt.OutboundLowBaseYr, rt.OutboundHighBaseYr, rt.InboundLowBaseYr, rt.InboundHighBaseYr));
            sb.AppendLine(string.Format(CultureInfo.InvariantCulture,
                " 💰 ROUNDTRIP VERGİ DAHİL TOPLAM ÜCRET    :  LOW: {0:0} {2}  |  HIGH: {1:0} {2}   (Toplam Vergi: +{3:0} USD)",
                rt.RoundtripLowTotalWithTax, rt.RoundtripHighTotalWithTax, rt.Currency, rt.TotalTaxUsd));
            sb.AppendLine(string.Format(CultureInfo.InvariantCulture,
                " 🔥 PEAK DURUMU                           :  {0}", rt.PeakSummary));

            List<FareWizardAnalysisResult> allScopeLegs = (_wizAnalysisResults != null && _wizAnalysisResults.Count > 0)
                ? _wizAnalysisResults
                : (rt.LegResults ?? new List<FareWizardAnalysisResult>());
            if (allScopeLegs.Count > 0)
            {
                sb.AppendLine();
                sb.Append(BuildUniqueRouteMonthlyTableText(allScopeLegs));
            }

            if (rt.LegResults != null)
            {
                foreach (FareWizardAnalysisResult leg in rt.LegResults)
                {
                    sb.AppendLine();
                    sb.AppendLine(BuildRichCommentaryForLegResult(leg));
                }
            }

            _rtbWizardDetailCommentary.Text = sb.ToString();
        }

        private string BuildUniqueRouteMonthlyTableText(List<FareWizardAnalysisResult> scopeLegs)
        {
            List<UniqueRouteMonthSummary> uniqueMonths = GroupFareWizardEngine.BuildUniqueRouteMonthSummaries(scopeLegs);
            if (uniqueMonths == null || uniqueMonths.Count == 0)
                return "";

            StringBuilder sb = new StringBuilder();
            sb.AppendLine(" 📊 BACAK BAZLI AYLIK ANALİZ (PARKUR VE TALEP EDİLEN AYLAR BAZINDA SEFERLERDEN BAĞIMSIZ TEKİL TABLO):");
            sb.AppendLine(" ──────────────────────────────────────────────────────────────────────────────────────────────────────────────────────────────────────");
            sb.AppendLine("  PARKUR  | TALEP EDİLEN AY    | GEÇMİŞ DÖNEM AYLIK (Sefer • Kap • LF% • Birim Gelir • Havuz)        | İLERİ TARİHLİ AYLIK (Konma • Kap • LF% • Birim Gelir)");
            sb.AppendLine(" ──────────────────────────────────────────────────────────────────────────────────────────────────────────────────────────────────────");
            foreach (UniqueRouteMonthSummary m in uniqueMonths)
            {
                string pastCell = m.HasPastMonthlyMatch
                    ? string.Format(CultureInfo.InvariantCulture, "{0}: {1}sfr, Kap:{2}, LF:%{3:0}(%{4:0}-%{5:0}), {6:0}${7}",
                        m.PastMatchedYm, m.PastTotalCycle, m.PastRealCapacity, m.PastAvgLfPct, m.PastMinLfPct, m.PastMaxLfPct, m.PastAvgUnitRev,
                        m.PastGivenCount > 0 ? string.Format(CultureInfo.InvariantCulture, ", Hvz:{0:0}", m.PastGivenAvgBaseYr) : "")
                    : "Geçmiş aylık veri yok";
                string fwdCell = m.HasForwardMonthlyMatch
                    ? string.Format(CultureInfo.InvariantCulture, "{0}: {1}knm, Kap:{2}, LF:%{3:0}(%{4:0}-%{5:0}), {6:0}$",
                        m.ForwardMatchedYm, m.ForwardTotalCycle, m.ForwardRealCapacity, m.ForwardAvgLfPct, m.ForwardMinLfPct, m.ForwardMaxLfPct, m.ForwardAvgUnitRev)
                    : "İleri aylık veri yok";

                sb.AppendLine(string.Format(CultureInfo.InvariantCulture,
                    "  {0,-7} | {1,-18} | {2,-67} | {3}",
                    m.MarketSemiRoute, m.RequestedMonthDisplay, pastCell, fwdCell));
            }
            sb.AppendLine(" ──────────────────────────────────────────────────────────────────────────────────────────────────────────────────────────────────────");
            foreach (UniqueRouteMonthSummary m in uniqueMonths)
            {
                sb.AppendLine(string.Format(CultureInfo.InvariantCulture,
                    " 📌 [{0} — {1}]: {2}",
                    m.MarketSemiRoute, m.RequestedMonthDisplay, m.MonthlyNarrative));
            }
            return sb.ToString();
        }

        private string BuildRichCommentaryForLegResult(FareWizardAnalysisResult r)
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("══════════════════════════════════════════════════════════════════════════════════════════════════════════════");
            sb.AppendLine(string.Format(CultureInfo.InvariantCulture,
                " 📌 SEFER #{0}: {1} ({2})  |  PARKUR: {3} [Tüm Rota: {4}]  |  TARİH: {5} ({6} • {7})  |  {8} PAX (%{9:0} Kabin • Kap:{10})",
                r.RowNumber, r.AgencyName, r.RefNo, r.MarketSemiRoute, r.FullJourneyRoutes, r.FlightDateText, r.RequestedDayOfWeekName, r.FlightYm, r.RequestedPax, r.CabinBlockSharePct, r.AircraftCapacity));
            sb.AppendLine("══════════════════════════════════════════════════════════════════════════════════════════════════════════════");
            if (!string.IsNullOrWhiteSpace(r.CapacityFormulaSummary))
            {
                sb.AppendLine(string.Format(CultureInfo.InvariantCulture,
                    " ✈ GERÇEK KAPASİTE & YÜZDELİK       :  {0}", r.CapacityFormulaSummary));
            }

            if (r.IsReligiousHolidayRequest && !string.IsNullOrWhiteSpace(r.HolidayMovementPredictionNote))
            {
                sb.AppendLine(string.Format(CultureInfo.InvariantCulture,
                    " 🌙 BAYRAM HAREKETİ TAHMİNİ          :  {0}", r.HolidayMovementPredictionNote));
                sb.AppendLine(string.Format(CultureInfo.InvariantCulture,
                    " 🔄 KAYDIRILMIŞ GEÇMİŞ BAYRAM KIYASI :  {0}", r.ShiftedPastHolidayWindowText));
            }
            else if (r.PastCalendarDateWasHolidayWarning && !string.IsNullOrWhiteSpace(r.PastCalendarDateHolidayWarningText))
            {
                sb.AppendLine(string.Format(CultureInfo.InvariantCulture,
                    " ⚠ BAYRAM KAYMASI AYRIM UYARISI     :  {0}", r.PastCalendarDateHolidayWarningText));
            }

            sb.AppendLine(string.Format(CultureInfo.InvariantCulture,
                " 🎯 ÖNERİLEN VERGİSİZ NET (Base+YR)  :  LOW (Düşük Ort.): {0:0} {2}   |   HIGH (Yüksek Ort.): {1:0} {2}",
                r.RecommendedLowBaseYr, r.RecommendedHighBaseYr, r.Currency));
            sb.AppendLine(string.Format(CultureInfo.InvariantCulture,
                " 💰 ÖNERİLEN VERGİ DAHİL TOPLAM      :  LOW: {0:0} {2}   |   HIGH: {1:0} {2}   (Parkur Vergisi: +{3:0} USD)",
                r.RecommendedLowTotalWithTax, r.RecommendedHighTotalWithTax, r.Currency, r.RouteTaxUsd));

            sb.AppendLine();
            sb.AppendLine(" 🧠 YIELD MANAGEMENT DETAYLI ANALİZ YORUMU:");
            string[] commLines = (r.YieldCommentary ?? "").Split(new char[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (string cl in commLines)
            {
                sb.AppendLine(" • " + cl.Trim());
            }

            if (r.IsReligiousHolidayRequest && r.MatchedPastHolidayGivenFares != null && r.MatchedPastHolidayGivenFares.Count > 0)
            {
                sb.AppendLine();
                sb.AppendLine(string.Format(CultureInfo.InvariantCulture,
                    " 🌙 GEÇMİŞ YILLARIN GERÇEK {0} DÖNEMLERİNDE VERİLEN GRUP ÜCRETLERİ ({1}):",
                    r.ReligiousHolidayCode == "RAMAZAN" ? "RAMAZAN BAYRAMI" : "KURBAN BAYRAMI",
                    r.ShiftedPastHolidayWindowText));
                foreach (PastGivenGroupFareRow g in r.MatchedPastHolidayGivenFares.Take(6))
                {
                    AppendPoolRowDetailLine(sb, "GEÇMİŞ BAYRAM", g);
                }
            }

            if (r.MatchedPastDowGivenFares != null && r.MatchedPastDowGivenFares.Count > 0)
            {
                sb.AppendLine();
                sb.AppendLine(string.Format(CultureInfo.InvariantCulture,
                    " 📅 GEÇEN SENE AYNI HAFTANIN GÜNÜ (DOW: {0}) VERİLEN GRUP TALEPLERİ (SÖMESTR / HAFTA SONU KAYMA ANALİZİ):",
                    r.RequestedDayOfWeekName.ToUpperInvariant()));
                foreach (PastGivenGroupFareRow g in r.MatchedPastDowGivenFares.Take(6))
                {
                    AppendPoolRowDetailLine(sb, "AYNI DOW (" + r.RequestedDayOfWeekName + ")", g);
                }
            }

            if (r.MatchedPastHistoryFares != null && r.MatchedPastHistoryFares.Count > 0)
            {
                sb.AppendLine();
                sb.AppendLine(" 📚 GEÇMİŞ TARİHLİ VERİLEN GRUP ÜCRETLERİ (TÜM PARKURLAR • 6=Seri / G=Hac-Umre / Münferit • TOPLAM & Base+YR):");
                foreach (PastGivenGroupFareRow g in r.MatchedPastHistoryFares.Take(6))
                {
                    AppendPoolRowDetailLine(sb, "GEÇMİŞ", g);
                }
            }

            if (r.MatchedFutureGivenFares != null && r.MatchedFutureGivenFares.Count > 0)
            {
                sb.AppendLine();
                sb.AppendLine(" 🚀 GELECEK / İLERİ TARİHLİ VERİLEN GRUP ÜCRETLERİ (TÜM PARKURLAR • 6=Seri / G=Hac-Umre / Münferit • TOPLAM & Base+YR):");
                foreach (PastGivenGroupFareRow g in r.MatchedFutureGivenFares.Take(6))
                {
                    AppendPoolRowDetailLine(sb, "İLERİ TARİH", g);
                }
            }

            if ((r.MatchedPastHistoryFares == null || r.MatchedPastHistoryFares.Count == 0) &&
                (r.MatchedFutureGivenFares == null || r.MatchedFutureGivenFares.Count == 0) &&
                r.MatchedPastGivenFares != null && r.MatchedPastGivenFares.Count > 0)
            {
                sb.AppendLine();
                sb.AppendLine(" 📚 HAVUZDAN EŞLEŞEN VERİLEN GRUP ÜCRETLERİ:");
                foreach (PastGivenGroupFareRow g in r.MatchedPastGivenFares.Take(6))
                {
                    AppendPoolRowDetailLine(sb, "HAVUZ", g);
                }
            }

            return sb.ToString();
        }

        private static void AppendPoolRowDetailLine(StringBuilder sb, string periodTag, PastGivenGroupFareRow g)
        {
            if (g == null) return;
            string cat = !string.IsNullOrWhiteSpace(g.GroupCategory) ? g.GroupCategory : RouteMileageAndTaxManager.ClassifyGroupCategoryByClass(g.ResClass);
            string stCode = !string.IsNullOrWhiteSpace(g.Status) ? g.Status.Trim().ToUpperInvariant() : "PC";
            string routes = !string.IsNullOrWhiteSpace(g.FullRequestRoutes) ? g.FullRequestRoutes : g.MarketSemiRoute;
            double gross = g.GrossTotalUnitFare > 0 ? g.GrossTotalUnitFare : g.GivenUnitFare;
            string dateAndDow = g.FlightDateText;
            if (g.ParsedFlightDate.HasValue)
            {
                dateAndDow = string.Format(CultureInfo.InvariantCulture, "{0} ({1})",
                    g.FlightDateText, RouteMileageAndTaxManager.GetTurkishDayOfWeekName(g.ParsedFlightDate.Value.DayOfWeek));
            }
            sb.AppendLine(string.Format(CultureInfo.InvariantCulture,
                "    ➔ [{0} | Statü: {1}] {2} | Acente: {3,-18} | {4,-9} (Sınıf:{5}) | Tüm Parkurlar: {6} | {7,3} PAX | Toplam:{8:0} {9} - Vergi:{10:0}$ = Base+YR:{11:0} {9} | Talep:{12}",
                periodTag,
                stCode,
                dateAndDow,
                g.AgencyName,
                cat,
                string.IsNullOrEmpty(g.ResClass) ? "-" : g.ResClass,
                routes,
                g.PaxCount,
                gross,
                g.Currency,
                g.TaxUsd,
                g.NetBaseYrUnitFare,
                string.IsNullOrEmpty(g.RequestNo) ? "-" : g.RequestNo));
        }

        private void RefreshPastGivenFaresPoolListView()
        {
            if (_lvWizardPastGivenFares == null) return;

            string q = (_txtWizPoolSearch != null ? _txtWizPoolSearch.Text : "").Trim().ToUpperInvariant();
            int catIdx = _cmbWizPoolCategoryFilter != null ? _cmbWizPoolCategoryFilter.SelectedIndex : 0;
            int perIdx = _cmbWizPoolPeriodFilter != null ? _cmbWizPoolPeriodFilter.SelectedIndex : 0;
            int curYear = DateTime.Today.Year;

            List<PastGivenGroupFareRow> source = _wizPastGivenFares ?? new List<PastGivenGroupFareRow>();
            IEnumerable<PastGivenGroupFareRow> query = source.Where(x => x != null);

            if (!string.IsNullOrEmpty(q))
            {
                query = query.Where(x =>
                    (x.MarketSemiRoute ?? "").ToUpperInvariant().Contains(q) ||
                    (x.FullRequestRoutes ?? "").ToUpperInvariant().Contains(q) ||
                    (x.AgencyName ?? "").ToUpperInvariant().Contains(q) ||
                    (x.FlightDateText ?? "").ToUpperInvariant().Contains(q) ||
                    (x.FlightYm ?? "").ToUpperInvariant().Contains(q) ||
                    (x.RequestNo ?? "").ToUpperInvariant().Contains(q) ||
                    (x.ResClass ?? "").ToUpperInvariant().Contains(q));
            }

            if (catIdx == 1)
                query = query.Where(x => string.Equals(x.GroupCategory, "Seri", StringComparison.OrdinalIgnoreCase));
            else if (catIdx == 2)
                query = query.Where(x => string.Equals(x.GroupCategory, "Hac/Umre", StringComparison.OrdinalIgnoreCase));
            else if (catIdx == 3)
                query = query.Where(x => string.Equals(x.GroupCategory, "Münferit", StringComparison.OrdinalIgnoreCase));

            if (perIdx == 1)
                query = query.Where(x => (x.Year > 0 && x.Year < curYear) || (x.ParsedFlightDate.HasValue && x.ParsedFlightDate.Value.Date < DateTime.Today));
            else if (perIdx == 2)
                query = query.Where(x => (x.Year >= curYear) || (x.ParsedFlightDate.HasValue && x.ParsedFlightDate.Value.Date >= DateTime.Today));

            List<PastGivenGroupFareRow> filtered = query.Take(1000).ToList();

            _lvWizardPastGivenFares.BeginUpdate();
            _lvWizardPastGivenFares.Items.Clear();

            ListViewItem[] items = new ListViewItem[filtered.Count];
            for (int i = 0; i < filtered.Count; i++)
            {
                PastGivenGroupFareRow g = filtered[i];
                bool isFuture = (g.Year >= curYear) || (g.ParsedFlightDate.HasValue && g.ParsedFlightDate.Value.Date >= DateTime.Today);
                string cat = !string.IsNullOrWhiteSpace(g.GroupCategory) ? g.GroupCategory : RouteMileageAndTaxManager.ClassifyGroupCategoryByClass(g.ResClass);
                double gross = g.GrossTotalUnitFare > 0 ? g.GrossTotalUnitFare : g.GivenUnitFare;

                string stCode = !string.IsNullOrWhiteSpace(g.Status) ? g.Status.Trim().ToUpperInvariant() : "PC";
                ListViewItem lvi = new ListViewItem(g.RequestNo ?? "");
                lvi.SubItems.Add(stCode);
                lvi.SubItems.Add(g.AgencyName ?? "");
                lvi.SubItems.Add(g.MarketSemiRoute ?? "");
                lvi.SubItems.Add(!string.IsNullOrWhiteSpace(g.FullRequestRoutes) ? g.FullRequestRoutes : (g.MarketSemiRoute ?? ""));
                lvi.SubItems.Add(cat);
                lvi.SubItems.Add(g.ResClass ?? "");
                lvi.SubItems.Add(isFuture ? "İleri Tarih" : "Geçmiş Yıl");
                lvi.SubItems.Add(g.FlightDateText ?? "");
                lvi.SubItems.Add(g.FlightYm ?? "");
                lvi.SubItems.Add(g.PaxCount.ToString(CultureInfo.InvariantCulture));
                lvi.SubItems.Add(gross.ToString("0", CultureInfo.InvariantCulture));
                lvi.SubItems.Add(g.TaxUsd.ToString("0", CultureInfo.InvariantCulture));
                lvi.SubItems.Add(g.NetBaseYrUnitFare.ToString("0", CultureInfo.InvariantCulture));
                lvi.SubItems.Add(g.Currency ?? "USD");
                lvi.SubItems.Add(g.Notes ?? "");
                items[i] = lvi;
            }
            if (items.Length > 0)
                _lvWizardPastGivenFares.Items.AddRange(items);

            _lvWizardPastGivenFares.EndUpdate();

            if (_lblWizPoolSummaryBanner != null)
            {
                HashSet<string> uniqueRoutes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                int seriCnt = 0;
                int hacCnt = 0;
                int pcCnt = 0, odCnt = 0, goCnt = 0, ocCnt = 0;
                for (int i = 0; i < source.Count; i++)
                {
                    PastGivenGroupFareRow r = source[i];
                    if (r == null) continue;
                    if (!string.IsNullOrEmpty(r.MarketSemiRoute))
                        uniqueRoutes.Add(r.MarketSemiRoute);
                    if (string.Equals(r.GroupCategory, "Seri", StringComparison.OrdinalIgnoreCase))
                        seriCnt++;
                    else if (string.Equals(r.GroupCategory, "Hac/Umre", StringComparison.OrdinalIgnoreCase))
                        hacCnt++;

                    string st = !string.IsNullOrWhiteSpace(r.Status) ? r.Status.Trim().ToUpperInvariant() : "PC";
                    if (st == "PC" || st == "PO" || st == "DP" || st == "BP") pcCnt++;
                    else if (st == "OD") odCnt++;
                    else if (st == "GO") goCnt++;
                    else if (st == "OC") ocCnt++;
                }
                int munfCnt = source.Count - seriCnt - hacCnt;
                _lblWizPoolSummaryBanner.Text = string.Format(
                    "📚 Havuzda toplam {0:N0} bacak kaydı var ({1} parkur)  |  Statüler: 🟢PC:{5:N0} • 🔴OD:{6:N0} • 🔵GO:{7:N0} • 🟠OC:{8:N0}  |  🟦 Seri: {2:N0} • 🕋 Hac/Umre: {3:N0} • 🛫 Münferit: {4:N0}",
                    source.Count, uniqueRoutes.Count, seriCnt, hacCnt, Math.Max(0, munfCnt), pcCnt, odCnt, goCnt, ocCnt);
            }
        }

        // =====================================================================
        // VERGİLER (USD) VE PEAK / MİL SEKMESİ OLAY İŞLEYİCİLERİ
        // =====================================================================
        private void RefreshWizardTaxesListView()
        {
            if (_lvWizardTaxes == null) return;
            string q = (_txtWizTaxSearch != null ? _txtWizTaxSearch.Text : "").Trim().ToUpperInvariant();
            string qCompact = q.Replace("-", "").Replace(" ", "");
            List<RouteTaxUsdEntry> source = _wizTaxEntries ?? new List<RouteTaxUsdEntry>();

            List<RouteTaxUsdEntry> filtered = string.IsNullOrEmpty(q)
                ? source
                : source.Where(x => x != null &&
                    ((x.RouteOrAirportCode ?? "").ToUpperInvariant().Contains(q) ||
                     (x.RouteOrAirportCode ?? "").Replace("-", "").ToUpperInvariant().Contains(qCompact) ||
                     (x.Description ?? "").ToUpperInvariant().Contains(q))).ToList();

            _lvWizardTaxes.BeginUpdate();
            _lvWizardTaxes.Items.Clear();
            foreach (RouteTaxUsdEntry e in filtered)
            {
                if (e == null) continue;
                ListViewItem lvi = new ListViewItem(e.RouteOrAirportCode);
                lvi.SubItems.Add(string.Format(CultureInfo.InvariantCulture, "{0:0.##} USD", e.TaxUsd));
                lvi.SubItems.Add(e.Description ?? "");
                lvi.Tag = e;
                _lvWizardTaxes.Items.Add(lvi);
            }
            _lvWizardTaxes.EndUpdate();
        }

        private void BtnAddUpdateWizardTax_Click(object sender, EventArgs e)
        {
            string code = RouteMileageAndTaxManager.NormalizeTaxKey(_txtWizTaxCode.Text);
            if (string.IsNullOrWhiteSpace(code) || code.Length < 3)
            {
                MessageBox.Show("Lütfen 3 harfli bir havalimanı kodu (örn. ESB, CDG, VKO) veya parkur kodu (örn. ESB-VKO) girin.",
                    "Kod Eksik", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            double usd = (double)_numWizTaxUsd.Value;
            string desc = (_txtWizTaxDesc.Text ?? "").Trim();
            if (string.IsNullOrEmpty(desc))
                desc = code + " Vergisi (USD)";

            RouteTaxUsdEntry existing = _wizTaxEntries.FirstOrDefault(x => string.Equals(x.RouteOrAirportCode, code, StringComparison.OrdinalIgnoreCase));
            if (existing != null)
            {
                existing.TaxUsd = usd;
                existing.Description = desc;
            }
            else
            {
                _wizTaxEntries.Add(new RouteTaxUsdEntry
                {
                    RouteOrAirportCode = code,
                    TaxUsd = usd,
                    Description = desc
                });
            }

            RouteMileageAndTaxManager.SaveRouteTaxesUsd(_wizTaxEntries);
            ApplyTaxAndPeakChangesToWizard();
            RefreshWizardTaxesListView();
        }

        private void BtnImportWizardTaxesFile_Click(object sender, EventArgs e)
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Title = "Havalimanı / Parkur Vergileri (USD) Excel veya CSV Dosyasını Seçin";
                ofd.Filter = "Excel ve CSV Dosyaları (*.xlsx;*.csv;*.txt;*.tsv)|*.xlsx;*.csv;*.txt;*.tsv|Tüm Dosyalar (*.*)|*.*";
                if (ofd.ShowDialog(this) != DialogResult.OK)
                    return;

                try
                {
                    List<RouteTaxUsdEntry> parsed = RouteMileageAndTaxManager.ParseTaxesFromFile(ofd.FileName);
                    if (parsed == null || parsed.Count == 0)
                    {
                        MessageBox.Show("Seçilen dosyada geçerli meydan/parkur kodu ve USD vergi sütunu bulunamadı.", "Veri Bulunamadı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    DialogResult modeDr = MessageBox.Show(
                        string.Format("Dosyada {0} adet USD vergi kaydı bulundu.\n\n• EVET (Yes): Mevcut vergi listesini tamamen silip SADECE yüklediğiniz bu listeyi kullan\n• HAYIR (No): Mevcut listeyle birleştir / üzerine güncelle", parsed.Count),
                        "Vergi Listesi Yükleme Modu",
                        MessageBoxButtons.YesNoCancel,
                        MessageBoxIcon.Question);
                    if (modeDr == DialogResult.Cancel)
                        return;

                    if (modeDr == DialogResult.Yes)
                        _wizTaxEntries.Clear();

                    MergeTaxEntriesIntoList(parsed);
                    MessageBox.Show(string.Format("{0} adet USD vergi kaydı başarıyla yüklendi ve tüm Base+YR hesaplamaları güncellendi.", parsed.Count),
                        "Vergiler Güncellendi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Vergi dosyası okunurken hata:\n" + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void BtnPasteWizardTaxes_Click(object sender, EventArgs e)
        {
            string clip = Clipboard.GetText();
            if (string.IsNullOrWhiteSpace(clip))
            {
                MessageBox.Show("Panoda yapıştırılacak vergi tablosu bulunamadı.", "Pano Boş", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            List<RouteTaxUsdEntry> parsed = RouteMileageAndTaxManager.ParseTaxesFromClipboardText(clip);
            if (parsed == null || parsed.Count == 0)
            {
                MessageBox.Show("Panodaki metinden geçerli Meydan/Parkur ve USD vergi ayrıştırılamadı (Örn: ESB  18).", "Format Uygun Değil", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            MergeTaxEntriesIntoList(parsed);
            MessageBox.Show(string.Format("Panodan {0} adet USD vergi kaydı eklendi/güncellendi.", parsed.Count),
                "Vergiler Güncellendi", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private void MergeTaxEntriesIntoList(List<RouteTaxUsdEntry> imported)
        {
            foreach (RouteTaxUsdEntry item in imported)
            {
                RouteTaxUsdEntry ex = _wizTaxEntries.FirstOrDefault(x => string.Equals(x.RouteOrAirportCode, item.RouteOrAirportCode, StringComparison.OrdinalIgnoreCase));
                if (ex != null)
                {
                    ex.TaxUsd = item.TaxUsd;
                    if (!string.IsNullOrWhiteSpace(item.Description))
                        ex.Description = item.Description;
                }
                else
                {
                    _wizTaxEntries.Add(item);
                }
            }

            RouteMileageAndTaxManager.SaveRouteTaxesUsd(_wizTaxEntries);
            ApplyTaxAndPeakChangesToWizard();
            RefreshWizardTaxesListView();
        }

        private void BtnDeleteSelectedWizardTax_Click(object sender, EventArgs e)
        {
            if (_lvWizardTaxes == null || _lvWizardTaxes.SelectedItems.Count == 0)
                return;

            foreach (ListViewItem sel in _lvWizardTaxes.SelectedItems)
            {
                RouteTaxUsdEntry entry = sel.Tag as RouteTaxUsdEntry;
                if (entry != null)
                    _wizTaxEntries.Remove(entry);
            }

            RouteMileageAndTaxManager.SaveRouteTaxesUsd(_wizTaxEntries);
            ApplyTaxAndPeakChangesToWizard();
            RefreshWizardTaxesListView();
        }

        private void RefreshWizardPeakRulesListView()
        {
            if (_lvWizardPeakRules == null) return;
            string q = (_txtWizPeakSearch != null ? _txtWizPeakSearch.Text : "").Trim().ToUpperInvariant();

            _lvWizardPeakRules.BeginUpdate();
            _lvWizardPeakRules.Items.Clear();

            if (_wizPeakRules != null)
            {
                IEnumerable<RoutePeakDateRule> query = _wizPeakRules.Where(x => x != null);
                if (!string.IsNullOrEmpty(q))
                {
                    query = query.Where(x =>
                        (x.RouteOrAirport ?? "").ToUpperInvariant().Contains(q) ||
                        (x.PeakName ?? "").ToUpperInvariant().Contains(q) ||
                        x.FormattedDateRange.ToUpperInvariant().Contains(q));
                }

                foreach (RoutePeakDateRule r in query
                    .OrderBy(x => string.Equals(x.RouteOrAirport, "GENEL", StringComparison.OrdinalIgnoreCase) ? 0 : 1)
                    .ThenBy(x => x.RouteOrAirport)
                    .ThenBy(x => x.StartDate))
                {
                    ListViewItem lvi = new ListViewItem(r.RouteOrAirport);
                    lvi.SubItems.Add(r.FormattedDateRange);
                    lvi.SubItems.Add(r.PeakName);
                    lvi.SubItems.Add(string.Format(CultureInfo.InvariantCulture, "+%{0:0}", Math.Round(r.PremiumPct, 0, MidpointRounding.AwayFromZero)));
                    lvi.Tag = r;
                    _lvWizardPeakRules.Items.Add(lvi);
                }
            }
            _lvWizardPeakRules.EndUpdate();
        }

        private void BtnAddWizardPeakRule_Click(object sender, EventArgs e)
        {
            string routeOrApt = RouteMileageAndTaxManager.NormalizeRouteOrAirportFilter(_txtWizPeakRoute.Text);
            DateTime sDt = _dtpWizPeakStart.Value.Date;
            DateTime eDt = _dtpWizPeakEnd.Value.Date;
            if (eDt < sDt) eDt = sDt;

            string name = (_txtWizPeakName.Text ?? "").Trim();
            if (string.IsNullOrEmpty(name))
                name = routeOrApt + " Peak Dönemi";

            _wizPeakRules.Add(new RoutePeakDateRule
            {
                RouteOrAirport = routeOrApt,
                StartDate = sDt,
                EndDate = eDt,
                PeakName = name,
                PremiumPct = (double)_numWizPeakPremPct.Value
            });

            RouteMileageAndTaxManager.SaveRoutePeakRules(_wizPeakRules);
            ApplyTaxAndPeakChangesToWizard();
            RefreshWizardPeakRulesListView();
        }

        private void BtnDeleteSelectedWizardPeakRule_Click(object sender, EventArgs e)
        {
            if (_lvWizardPeakRules == null || _lvWizardPeakRules.SelectedItems.Count == 0)
                return;

            foreach (ListViewItem sel in _lvWizardPeakRules.SelectedItems)
            {
                RoutePeakDateRule rule = sel.Tag as RoutePeakDateRule;
                if (rule != null)
                    _wizPeakRules.Remove(rule);
            }

            RouteMileageAndTaxManager.SaveRoutePeakRules(_wizPeakRules);
            ApplyTaxAndPeakChangesToWizard();
            RefreshWizardPeakRulesListView();
        }

        private void UpdateMileageProrationSimulatorLabel()
        {
            if (_lblWizMileSimOutput == null || _txtWizMileSimRoutes == null || _numWizMileSimTotalFare == null)
                return;

            List<string> segs = GroupFareWizardEngine.ExtractAllSemiRoutesFromText(_txtWizMileSimRoutes.Text);
            if (segs.Count == 0)
            {
                _lblWizMileSimOutput.Text = "Lütfen en az 1 geçerli parkur girin (Örn: MAD-ESB, ESB-GYD).";
                return;
            }

            int[] segMiles;
            int totMiles;
            double[] shares = RouteMileageAndTaxManager.CalculateMileageProrationShares(segs, out segMiles, out totMiles);
            double totalFare = (double)_numWizMileSimTotalFare.Value;

            List<string> parts = new List<string>();
            for (int i = 0; i < segs.Count; i++)
            {
                double legFare = Math.Round(totalFare * shares[i], 0, MidpointRounding.AwayFromZero);
                double legPct = Math.Round(shares[i] * 100.0, 0, MidpointRounding.AwayFromZero);
                parts.Add(string.Format(CultureInfo.InvariantCulture,
                    "{0}: {1} mil (%{2:0}) ➔ {3:0}$",
                    segs[i], segMiles[i], legPct, legFare));
            }
            _lblWizMileSimOutput.Text = string.Join("  |  ", parts.ToArray()) + string.Format(CultureInfo.InvariantCulture, "  (Toplam: {0} mil)", totMiles);
        }

        private void RefreshWizardRouteMilesListView()
        {
            if (_lvWizardRouteMiles == null) return;
            string q = (_txtWizMilesSearch != null ? _txtWizMilesSearch.Text : "").Trim().ToUpperInvariant();
            int hubFilterIdx = _cmbWizMilesHubFilter != null ? _cmbWizMilesHubFilter.SelectedIndex : 0;
            List<KeyValuePair<string, int>> catalog = RouteMileageAndTaxManager.GetAllKnownRouteMilesCatalog();

            if (hubFilterIdx == 1)
            {
                catalog = catalog.Where(x => x.Key.StartsWith("SAW-", StringComparison.OrdinalIgnoreCase) || x.Key.EndsWith("-SAW", StringComparison.OrdinalIgnoreCase)).ToList();
            }
            else if (hubFilterIdx == 2)
            {
                catalog = catalog.Where(x => x.Key.StartsWith("ESB-", StringComparison.OrdinalIgnoreCase) || x.Key.EndsWith("-ESB", StringComparison.OrdinalIgnoreCase)).ToList();
            }
            else if (hubFilterIdx == 3)
            {
                catalog = catalog.Where(x => x.Key.StartsWith("AYT-", StringComparison.OrdinalIgnoreCase) || x.Key.EndsWith("-AYT", StringComparison.OrdinalIgnoreCase)).ToList();
            }
            else if (hubFilterIdx == 4)
            {
                catalog = catalog.Where(x =>
                    !x.Key.StartsWith("SAW-", StringComparison.OrdinalIgnoreCase) && !x.Key.EndsWith("-SAW", StringComparison.OrdinalIgnoreCase) &&
                    !x.Key.StartsWith("ESB-", StringComparison.OrdinalIgnoreCase) && !x.Key.EndsWith("-ESB", StringComparison.OrdinalIgnoreCase) &&
                    !x.Key.StartsWith("AYT-", StringComparison.OrdinalIgnoreCase) && !x.Key.EndsWith("-AYT", StringComparison.OrdinalIgnoreCase)).ToList();
            }

            if (!string.IsNullOrEmpty(q))
            {
                catalog = catalog.Where(x => x.Key.ToUpperInvariant().Contains(q)).ToList();
            }

            _lvWizardRouteMiles.BeginUpdate();
            _lvWizardRouteMiles.Items.Clear();

            foreach (KeyValuePair<string, int> kv in catalog.Take(3000))
            {
                int miles = kv.Value;
                int km = (int)Math.Round(miles * 1.60934, MidpointRounding.AwayFromZero);
                string o, d;
                GroupFareWizardEngine.SplitSemiRoute(kv.Key, out o, out d);
                bool isDom = RouteMileageAndTaxManager.IsTurkishAirport(o) && RouteMileageAndTaxManager.IsTurkishAirport(d) && o != "ECN" && d != "ECN";

                string hubTag = "";
                if (string.Equals(o, "SAW", StringComparison.OrdinalIgnoreCase) || string.Equals(d, "SAW", StringComparison.OrdinalIgnoreCase))
                    hubTag = "1. SAW Hub • ";
                else if (string.Equals(o, "ESB", StringComparison.OrdinalIgnoreCase) || string.Equals(d, "ESB", StringComparison.OrdinalIgnoreCase))
                    hubTag = "2. ESB Hub • ";
                else if (string.Equals(o, "AYT", StringComparison.OrdinalIgnoreCase) || string.Equals(d, "AYT", StringComparison.OrdinalIgnoreCase))
                    hubTag = "3. AYT Hub • ";

                ListViewItem lvi = new ListViewItem(kv.Key);
                lvi.SubItems.Add(miles.ToString(CultureInfo.InvariantCulture) + " mil");
                lvi.SubItems.Add(km.ToString(CultureInfo.InvariantCulture) + " km");
                lvi.SubItems.Add(hubTag + (isDom ? "İç Hat (DOM)" : "Dış Hat / Kıbrıs (INT)"));
                _lvWizardRouteMiles.Items.Add(lvi);
            }

            _lvWizardRouteMiles.EndUpdate();
        }

        // =====================================================================
        // DIŞA AKTARIM: TALEP LİSTESİNİ Base+YR DOLDUR + WORD (.DOCX) + PDF (.PDF) + EXCEL (.XLSX)
        // =====================================================================
        private bool EnsureWizardAnalysisReadyForExport()
        {
            if (_wizAnalysisResults == null || _wizAnalysisResults.Count == 0)
            {
                if (_wizAgencyRequests != null && _wizAgencyRequests.Count > 0)
                {
                    RunWizardAnalysis(false);
                }
                else
                {
                    MessageBox.Show("Dışa aktarılacak analiz sonucu bulunmuyor. Lütfen önce acente talebi yükleyip ücret çalışmasını başlatın.",
                        "Sonuç Yok", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return false;
                }
            }
            return _wizAnalysisResults != null && _wizAnalysisResults.Count > 0;
        }

        private void BtnFillAgencyRequestExcel_Click(object sender, EventArgs e)
        {
            if (!EnsureWizardAnalysisReadyForExport())
                return;

            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Title = "Önerilen 'Base+YR' Ücretleri İşlenmiş Talep Listesini Kaydet";
                string defaultExt = ".xlsx";
                if (!string.IsNullOrWhiteSpace(_lastLoadedAgencyRequestFilePath) && File.Exists(_lastLoadedAgencyRequestFilePath))
                {
                    string srcExt = (Path.GetExtension(_lastLoadedAgencyRequestFilePath) ?? ".xlsx").ToLowerInvariant();
                    string srcBase = Path.GetFileNameWithoutExtension(_lastLoadedAgencyRequestFilePath);
                    defaultExt = srcExt == ".csv" ? ".csv" : ".xlsx";
                    sfd.FileName = srcBase + "_BaseYR_Doldurulmus" + defaultExt;
                }
                else
                {
                    sfd.FileName = string.Format("AJet_Talep_Listesi_BaseYR_Doldurulmus_{0:yyyyMMdd_HHmm}.xlsx", DateTime.Now);
                }

                sfd.Filter = "Excel Çalışma Kitabı (*.xlsx)|*.xlsx|CSV Dosyası (*.csv)|*.csv";
                if (defaultExt == ".csv") sfd.FilterIndex = 2;

                if (sfd.ShowDialog(this) != DialogResult.OK)
                    return;

                try
                {
                    int updatedRows;
                    FareWizardDocumentExporter.FillAgencyRequestExcelWithBaseYr(
                        _lastLoadedAgencyRequestFilePath,
                        sfd.FileName,
                        _wizAnalysisResults,
                        out updatedRows);

                    if (MessageBox.Show(
                        string.Format("Talep listesinin 'Base+YR' sütununa önerilen grup ücretleri başarıyla işlendi ({0} satır güncellendi):\n\n{1}\n\nDosyayı şimdi açmak ister misiniz?",
                            updatedRows, sfd.FileName),
                        "Talep Listesi Dolduruldu (Base+YR)", MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                    {
                        Process.Start(sfd.FileName);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Talep listesi doldurulurken hata:\n" + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void BtnExportWizardWord_Click(object sender, EventArgs e)
        {
            if (!EnsureWizardAnalysisReadyForExport())
                return;

            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Title = "Sefer Sefer Detaylı Analiz Raporunu Word (.docx) Olarak Kaydet";
                sfd.Filter = "Microsoft Word Belgesi (*.docx)|*.docx";
                sfd.FileName = string.Format("AJet_Sefer_Bazli_Grup_Ucret_Analizi_{0:yyyyMMdd_HHmm}.docx", DateTime.Now);

                if (sfd.ShowDialog(this) != DialogResult.OK)
                    return;

                try
                {
                    FareWizardDocumentExporter.ExportAnalysisToWordDocx(sfd.FileName, _wizAnalysisResults, _wizRoundtripResults);
                    if (MessageBox.Show(
                        "Sefer sefer yapılan detaylı Yield Management, Mil Prorasyonu, Vergisiz (Base+YR) & Vergi Dahil Toplam ve Roundtrip analiz raporu Word (.docx) formatında oluşturuldu.\n\nDosyayı şimdi açmak ister misiniz?",
                        "Word Raporu (.docx) Hazır", MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                    {
                        Process.Start(sfd.FileName);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Word raporu oluşturulurken hata:\n" + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void BtnExportWizardPdf_Click(object sender, EventArgs e)
        {
            if (!EnsureWizardAnalysisReadyForExport())
                return;

            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Title = "Sefer Sefer Detaylı Analiz Raporunu PDF (.pdf) Olarak Kaydet";
                sfd.Filter = "PDF Belgesi (*.pdf)|*.pdf";
                sfd.FileName = string.Format("AJet_Sefer_Bazli_Grup_Ucret_Analizi_{0:yyyyMMdd_HHmm}.pdf", DateTime.Now);

                if (sfd.ShowDialog(this) != DialogResult.OK)
                    return;

                try
                {
                    Cursor.Current = Cursors.WaitCursor;
                    FareWizardDocumentExporter.ExportAnalysisToPdf(sfd.FileName, _wizAnalysisResults, _wizRoundtripResults);
                    Cursor.Current = Cursors.Default;

                    if (MessageBox.Show(
                        "Sefer sefer yapılan detaylı analiz raporu PDF (.pdf) formatında oluşturuldu.\n\nDosyayı şimdi açmak ister misiniz?",
                        "PDF Raporu (.pdf) Hazır", MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                    {
                        Process.Start(sfd.FileName);
                    }
                }
                catch (Exception ex)
                {
                    Cursor.Current = Cursors.Default;
                    MessageBox.Show("PDF raporu oluşturulurken hata:\n" + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void BtnExportWizardExcel_Click(object sender, EventArgs e)
        {
            if (!EnsureWizardAnalysisReadyForExport())
                return;

            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Title = "Karşılaştırmalı Grup Ücreti Çalışma Raporunu Kaydet";
                sfd.Filter = "Excel Çalışma Kitabı (*.xlsx)|*.xlsx";
                sfd.FileName = string.Format("AJet_Grup_Ucret_Calismasi_{0:yyyyMMdd_HHmm}.xlsx", DateTime.Now);

                if (sfd.ShowDialog(this) != DialogResult.OK)
                    return;

                try
                {
                    GroupFareWizardEngine.ExportWizardAnalysisToExcelXlsx(
                        sfd.FileName,
                        _wizAnalysisResults,
                        _wizPastGivenFares,
                        _wizPastFlights,
                        _wizForwardFlights);

                    if (MessageBox.Show(
                        "4 Sayfalık Karşılaştırmalı Grup Ücreti Çalışma Raporu başarıyla oluşturuldu:\n\n" +
                        "• 1_Grup_Ucret_Calismasi (Semiroute Bacak Bazlı Analiz + Peak + Base+YR & Vergi Dahil Toplam)\n" +
                        "• 2_Roundtrip_Onerilen_Ucretler (CDGESB-ESBCDG Gidiş-Dönüş Önerilen Ücretler)\n" +
                        "• 3_Grup_Ucretleri_Havuzu (Tüm Parkurlar + 6=Seri / G=Hac-Umre / Münferit + Mil Prorasyonu + Base+YR)\n" +
                        "• 4_Parkur_Performans_Ozeti\n\n" +
                        "Dosyayı şimdi açmak ister misiniz?",
                        "Excel Raporu Hazır", MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                    {
                        Process.Start(sfd.FileName);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Excel raporu kaydedilirken hata:\n" + ex.Message, "Kayıt Hatası", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void CopySelectedWizardResultToClipboard()
        {
            if (_wizardGridViewMode == 1 && _lvWizardRoundtripResults != null && _lvWizardRoundtripResults.SelectedItems.Count > 0)
            {
                RoundtripFareWizardSummary rt = _lvWizardRoundtripResults.SelectedItems[0].Tag as RoundtripFareWizardSummary;
                if (rt != null)
                {
                    string rtText = string.Format(CultureInfo.InvariantCulture,
                        "{0}\t{1}\t{2}\t{3} PAX\tRoundtrip Base+YR LOW: {4:0} / HIGH: {5:0} {6}\tVergi: {7:0}$\tVergi Dahil LOW: {8:0} / HIGH: {9:0} {6}",
                        rt.RefNo, rt.AgencyName, rt.RoundtripRouteCode, rt.PaxCount,
                        rt.RoundtripLowBaseYr, rt.RoundtripHighBaseYr, rt.Currency, rt.TotalTaxUsd, rt.RoundtripLowTotalWithTax, rt.RoundtripHighTotalWithTax);
                    Clipboard.SetText(rtText);
                }
                return;
            }

            if (_lvWizardResults == null || _lvWizardResults.SelectedItems.Count == 0)
                return;

            FareWizardAnalysisResult r = _lvWizardResults.SelectedItems[0].Tag as FareWizardAnalysisResult;
            if (r == null) return;

            string text = string.Format(CultureInfo.InvariantCulture,
                "{0}\t{1}\t{2}\t{3} PAX\tBase+YR LOW: {4:0} / HIGH: {5:0} {6}\tVergi: {7:0}$\tToplam LOW: {8:0} / HIGH: {9:0} {6}\t{10}",
                r.AgencyName, r.MarketSemiRoute, r.FlightDateText, r.RequestedPax,
                r.RecommendedLowBaseYr, r.RecommendedHighBaseYr, r.Currency, r.RouteTaxUsd, r.RecommendedLowTotalWithTax, r.RecommendedHighTotalWithTax,
                r.YieldCommentary);
            Clipboard.SetText(text);
        }

    }
}
