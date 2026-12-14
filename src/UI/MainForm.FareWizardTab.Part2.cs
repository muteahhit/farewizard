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
                List<PastGivenGroupFareRow> givenRef = GetCombinedGivenFaresForWizard();
                List<RoutePeakDateRule> peakRef = _wizPeakRules;
                List<RouteTaxUsdEntry> taxRef = _wizTaxEntries;
                ManualReferencePricingOptions manualOpts = ManualReferencePricingOptions.FromConfig(_config);

                Tuple<List<FareWizardAnalysisResult>, List<RoundtripFareWizardSummary>> analysisPair = await Task.Run(() =>
                {
                    List<FareWizardAnalysisResult> res = GroupFareWizardEngine.AnalyzeRequests(
                        parsed, pastRef, fwRef, givenRef, cap, peakRef, taxRef, manualOpts);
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

            if (_wizardGridViewMode == 1 && _lvWizardRoundtripResults != null && _lvWizardRoundtripResults.Items.Count > 0)
            {
                _lvWizardRoundtripResults.SelectedItems.Clear();
                int lastIdx = _lvWizardRoundtripResults.Items.Count - 1;
                _lvWizardRoundtripResults.Items[lastIdx].Selected = true;
                _lvWizardRoundtripResults.EnsureVisible(lastIdx);
            }
            else if (_lvWizardResults != null && _lvWizardResults.Items.Count > 0)
            {
                _lvWizardResults.SelectedItems.Clear();
                int lastIdx = _lvWizardResults.Items.Count - 1;
                _lvWizardResults.Items[lastIdx].Selected = true;
                _lvWizardResults.EnsureVisible(lastIdx);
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

        private List<PastGivenGroupFareRow> GetCombinedGivenFaresForWizard()
        {
            int manualCnt = _wizManualSeriesRefs != null ? _wizManualSeriesRefs.Count : 0;
            int poolCnt = _wizPastGivenFares != null ? _wizPastGivenFares.Count : 0;
            List<PastGivenGroupFareRow> combined = new List<PastGivenGroupFareRow>(manualCnt + poolCnt);
            if (manualCnt > 0) combined.AddRange(_wizManualSeriesRefs);
            if (poolCnt > 0) combined.AddRange(_wizPastGivenFares);
            return combined;
        }

        private void OpenManualSeriesInPoolTab()
        {
            if (_cmbWizPoolSourceFilter != null && _cmbWizPoolSourceFilter.Items.Count > 1)
                _cmbWizPoolSourceFilter.SelectedIndex = 1;
            SwitchWizardSubTab(1);
        }

        private void OnManualRefSettingsChanged()
        {
            if (_suppressManualRefUiEvents || _config == null)
                return;

            if (_chkWizManualRefEnabled != null)
                _config.ManualRefAnchorEnabled = _chkWizManualRefEnabled.Checked;
            if (_numWizManualYoYValue != null)
                _config.ManualRefYoYIncreaseValue = (double)_numWizManualYoYValue.Value;
            if (_cmbWizManualYoYMode != null)
                _config.ManualRefYoYIncreaseMode = (_cmbWizManualYoYMode.SelectedIndex == 1) ? "USD" : "PCT";

            _config.Save();
            if (_wizAgencyRequests != null && _wizAgencyRequests.Count > 0)
            {
                RunWizardAnalysis(false);
            }
        }

        private async void LoadManualSeriesReferenceDialog(bool appendMode)
        {
            using (OpenFileDialog ofd = new OpenFileDialog())
            {
                ofd.Title = "Eski Talepler (Pusula Series Excel Formatı — Base+YR Toplam Vergisiz Ücret) Seçin";
                ofd.Filter = "Excel ve Veri Dosyaları (*.xlsx;*.csv;*.txt;*.tsv)|*.xlsx;*.csv;*.txt;*.tsv|Tüm Dosyalar (*.*)|*.*";
                ofd.Multiselect = true;

                if (ofd.ShowDialog(this) != DialogResult.OK)
                    return;

                string[] selectedFiles = ofd.FileNames;
                try
                {
                    this.UseWaitCursor = true;
                    if (_lblWizManualRefStatus != null)
                        _lblWizManualRefStatus.Text = "⏳ Yükleniyor...";

                    List<PastGivenGroupFareRow> loaded = await Task.Run(() =>
                    {
                        List<PastGivenGroupFareRow> list = new List<PastGivenGroupFareRow>();
                        foreach (string file in selectedFiles)
                        {
                            List<PastGivenGroupFareRow> parsed = GroupFareWizardEngine.ParseManualSeriesReferenceFile(file);
                            if (parsed != null && parsed.Count > 0)
                                list.AddRange(parsed);
                        }
                        return list;
                    });

                    if (loaded.Count == 0)
                    {
                        RefreshWizardDataStatusLabels();
                        MessageBox.Show(
                            "Seçilen Series Excel dosyasında geçerli parkur ve Base+YR / Class ücret kaydı bulunamadı!\n\nDesteklenen Pusula Series sütunları:\n• AGT NAME / Acente, PAX, DEP DATE 1/2, DEP 1..4, ARR 1..4, CLASS 1..4, Base+YR (toplam vergisiz ücret), Talep No",
                            "Kayıt Bulunamadı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    if (!appendMode || _wizManualSeriesRefs == null)
                        _wizManualSeriesRefs = loaded;
                    else
                        _wizManualSeriesRefs.AddRange(loaded);

                    List<PastGivenGroupFareRow> snapshot = new List<PastGivenGroupFareRow>(_wizManualSeriesRefs);
                    await Task.Run(() => GroupFareWizardEngine.SaveManualSeriesReferencesToCache(snapshot));

                    RefreshWizardDataStatusLabels();
                    RefreshPastGivenFaresPoolListView();
                    if (_wizAgencyRequests != null && _wizAgencyRequests.Count > 0)
                        RunWizardAnalysis(false);

                    int distinctRoutes = loaded.Select(x => x.MarketSemiRoute).Distinct(StringComparer.OrdinalIgnoreCase).Count();
                    int distinctAgencies = loaded.Select(x => x.AgencyName).Distinct(StringComparer.OrdinalIgnoreCase).Count();
                    MessageBox.Show(
                        string.Format(
                            "⭐ {0} adet Manuel Series bacak referansı yüklendi ({1} parkur, {2} acente).\nToplam Manuel Series Referansı: {3} kayıt.\n\nNot: Base+YR sütunundaki toplam vergisiz ücret segmentlere mil oranıyla dağıtıldı ve ücret önerilerinde ana referans olarak aktif edildi.",
                            loaded.Count, distinctRoutes, distinctAgencies, _wizManualSeriesRefs.Count),
                        "Manuel Series Referansları Yüklendi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    RefreshWizardDataStatusLabels();
                    MessageBox.Show("Series Excel yüklenirken hata:\n" + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                finally
                {
                    this.UseWaitCursor = false;
                }
            }
        }

        private void ClearManualSeriesReferences()
        {
            if (_wizManualSeriesRefs == null || _wizManualSeriesRefs.Count == 0)
            {
                MessageBox.Show("Temizlenecek manuel Series referans kaydı yok.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (MessageBox.Show(
                string.Format("Yüklü {0:N0} adet Manuel Series Referans kaydını temizlemek istiyor musunuz?\n(Genel veri havuzu etkilenmez.)", _wizManualSeriesRefs.Count),
                "Manuel Referansları Temizle", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;

            _wizManualSeriesRefs.Clear();
            GroupFareWizardEngine.SaveManualSeriesReferencesToCache(_wizManualSeriesRefs);
            RefreshPastGivenFaresPoolListView();
            RefreshWizardDataStatusLabels();
            if (_wizAgencyRequests != null && _wizAgencyRequests.Count > 0)
                RunWizardAnalysis(false);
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
            List<PastGivenGroupFareRow> combinedGiven = GetCombinedGivenFaresForWizard();
            ManualReferencePricingOptions manualOpts = ManualReferencePricingOptions.FromConfig(_config);

            _wizAnalysisResults = GroupFareWizardEngine.AnalyzeRequests(
                _wizAgencyRequests,
                _wizPastFlights,
                _wizForwardFlights,
                combinedGiven,
                cap,
                _wizPeakRules,
                _wizTaxEntries,
                manualOpts);

            _wizRoundtripResults = GroupFareWizardEngine.BuildRoundtripSummaries(_wizAnalysisResults);

            RefreshWizardResultsGrid();
            RefreshWizardDataStatusLabels();
        }

        private void ApplyTaxAndPeakChangesToWizard()
        {
            if (_wizManualSeriesRefs != null && _wizManualSeriesRefs.Count > 0)
            {
                GroupFareWizardEngine.EnrichAndProratePoolFares(_wizManualSeriesRefs, _wizTaxEntries);
            }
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
                    ? string.Format("🟢 {0:N0} geçmiş sefer ({1} parkur • Kap: {2})", cnt, routes, avgPastCap)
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
                    ? string.Format("🟢 {0:N0} ileri sefer ({1} parkur • Kap: {2})", cnt, routes, avgFwCap)
                    : "⚪ Henüz ileri tarihli uçuş raporu yüklenmedi";
                _lblWizForwardFlightsStatus.ForeColor = cnt > 0 ? Color.FromArgb(14, 98, 45) : BrandTextMuted;
            }

            if (_lblWizManualRefStatus != null)
            {
                int mCnt = _wizManualSeriesRefs != null ? _wizManualSeriesRefs.Count : 0;
                _lblWizManualRefStatus.Text = mCnt > 0
                    ? string.Format("⭐ {0:N0} kayıt yüklü", mCnt)
                    : "⚪ 0 kayıt";
                _lblWizManualRefStatus.ForeColor = mCnt > 0 ? Color.FromArgb(160, 92, 0) : BrandTextMuted;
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
                int mCnt = _wizManualSeriesRefs != null ? _wizManualSeriesRefs.Count : 0;
                int gCnt = _wizPastGivenFares != null ? _wizPastGivenFares.Count : 0;
                int tCnt = _wizTaxEntries != null ? _wizTaxEntries.Count : 0;
                int pCnt = _wizPeakRules != null ? _wizPeakRules.Count : 0;
                _lblWizPastGivenStatusBadge.Text = string.Format("⭐ {0:N0} Manuel | 📚 {1:N0} Havuz | 💰 {2} Vergi | 🔥 {3} Peak", mCnt, gCnt, tCnt, pCnt);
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
                if (_wizRoundtripResults != null && _wizRoundtripResults.Count > 0)
                {
                    double avgLow = Math.Round(_wizRoundtripResults.Average(x => x.RoundtripLowBaseYr), 0, MidpointRounding.AwayFromZero);
                    double avgHigh = Math.Round(_wizRoundtripResults.Average(x => x.RoundtripHighBaseYr), 0, MidpointRounding.AwayFromZero);
                    string cur = _wizRoundtripResults[0].Currency;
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
                int manualMatchCount = _wizAnalysisResults != null ? _wizAnalysisResults.Count(x => x.UsedManualReferenceAnchor) : 0;
                _lblWizKpiDisplacedCount.Text = manualMatchCount > 0
                    ? string.Format("⭐ {0} Manuel Ref | {1} İkame | 🔥 {2} Peak", manualMatchCount, dispCount, peakCount)
                    : string.Format("{0} İkame Sefer | 🔥 {1} Peak", dispCount, peakCount);
            }

            if (_lblWizKpiPoolCount != null)
            {
                int fTotal = (_wizPastFlights != null ? _wizPastFlights.Count : 0) + (_wizForwardFlights != null ? _wizForwardFlights.Count : 0);
                int gTotal = (_wizPastGivenFares != null ? _wizPastGivenFares.Count : 0) + (_wizManualSeriesRefs != null ? _wizManualSeriesRefs.Count : 0);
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
                        double jLowLeg = r.JourneyLowBaseYr > 0 ? r.JourneyLowBaseYr : r.RecommendedLowBaseYr;
                        double jHighLeg = r.JourneyHighBaseYr > 0 ? r.JourneyHighBaseYr : r.RecommendedHighBaseYr;
                        double jPrimLeg = r.JourneyPrimaryBaseYr > 0 ? r.JourneyPrimaryBaseYr : r.PrimaryRecommendedBaseYr;
                        lvi.SubItems.Add(string.Format(CultureInfo.InvariantCulture, "LOW: {0:0} | HIGH: {1:0} {2}", jLowLeg, jHighLeg, r.Currency));
                        lvi.SubItems.Add(string.Format(CultureInfo.InvariantCulture, "{0:0} {1}", jPrimLeg, r.Currency));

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
            }

            // 1 (Varsayılan). Total Base+YR (Vergisiz) Önerilen Ücretler Tablosu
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
                        lvi.SubItems.Add(string.Format(CultureInfo.InvariantCulture, "LOW: {0:0} | HIGH: {1:0} {2}", rt.RoundtripLowBaseYr, rt.RoundtripHighBaseYr, rt.Currency));
                        lvi.SubItems.Add(string.Format(CultureInfo.InvariantCulture, "{0:0} {1}", rt.RoundtripRecommendedBaseYr, rt.Currency));
                        lvi.SubItems.Add(!string.IsNullOrWhiteSpace(rt.ManualReferenceSummary) ? rt.ManualReferenceSummary : "Yield Modeli");

                        if (rt.HasPeakLeg)
                        {
                            lvi.BackColor = RowErrorBack;
                            lvi.ForeColor = RowErrorFore;
                        }
                        else if (rt.UsedManualReferenceAnchor)
                        {
                            lvi.BackColor = Color.FromArgb(255, 250, 232);
                            lvi.ForeColor = Color.FromArgb(120, 62, 0);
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

            bool rtVisible = _lvWizardRoundtripResults != null && _lvWizardRoundtripResults.Visible;
            if (rtVisible && _lvWizardRoundtripResults.Items.Count > 0)
            {
                _lvWizardRoundtripResults.Items[0].Selected = true;
            }
            else if (_lvWizardResults != null && _lvWizardResults.Items.Count > 0)
            {
                _lvWizardResults.Items[0].Selected = true;
            }
            else if (_rtbWizardDetailCommentary != null)
            {
                _rtbWizardDetailCommentary.Clear();
            }

            if (_btnWizViewRoundtrip != null)
            {
                int rtCnt = _wizRoundtripResults != null ? _wizRoundtripResults.Count : 0;
                _btnWizViewRoundtrip.Text = string.Format("💰 1. Önerilen Total Base+YR ({0})", rtCnt);
            }
            if (_btnWizViewSemiRoute != null)
            {
                int sCnt = _wizAnalysisResults != null ? _wizAnalysisResults.Count : 0;
                _btnWizViewSemiRoute.Text = string.Format("✈ 2. Bacak Bazlı Uçuş Analizi ({0})", sCnt);
            }
        }

        private void LvWizardResults_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (_lvWizardResults == null || _lvWizardResults.SelectedItems.Count == 0 || _rtbWizardDetailCommentary == null)
                return;

            FareWizardAnalysisResult r = _lvWizardResults.SelectedItems[0].Tag as FareWizardAnalysisResult;
            if (r == null) return;

            _rtbWizardDetailCommentary.Clear();
            AppendStyledLegCommentary(_rtbWizardDetailCommentary, r);
            _rtbWizardDetailCommentary.SelectionStart = 0;
            _rtbWizardDetailCommentary.ScrollToCaret();
        }

        private void LvWizardRoundtripResults_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (_lvWizardRoundtripResults == null || _lvWizardRoundtripResults.SelectedItems.Count == 0 || _rtbWizardDetailCommentary == null)
                return;

            RoundtripFareWizardSummary rt = _lvWizardRoundtripResults.SelectedItems[0].Tag as RoundtripFareWizardSummary;
            if (rt == null) return;

            _rtbWizardDetailCommentary.Clear();

            string datesInfo = rt.InboundDateText != "-"
                ? (rt.OutboundDateText + " ➔ " + rt.InboundDateText)
                : rt.OutboundDateText;
            AppendRtbLine(_rtbWizardDetailCommentary,
                string.Format(CultureInfo.InvariantCulture, "TALEP #{0}  •  {1} ({2})  •  {3}  •  {4}  •  {5} PAX",
                    rt.JourneyNo, rt.RoundtripRouteCode, rt.FormattedItinerary, datesInfo, rt.AgencyName, rt.PaxCount),
                Color.White, true, 9.5f);
            AppendRtbLine(_rtbWizardDetailCommentary, "──────────────────────────────────────────────────────────────────────────────────", Color.FromArgb(51, 82, 122), false, 8f);

            List<FareWizardAnalysisResult> legs = rt.LegResults ?? new List<FareWizardAnalysisResult>();

            // 1. ÖNERİLEN ÜCRET (TOTAL Base+YR — VERGİSİZ)
            AppendRtbLine(_rtbWizardDetailCommentary, "1. ÖNERİLEN ÜCRET (TOTAL Base+YR — VERGİSİZ)", Color.FromArgb(56, 189, 248), true, 8.75f);
            AppendRtbLine(_rtbWizardDetailCommentary,
                string.Format(CultureInfo.InvariantCulture, "   • Total Base+YR (Vergisiz): LOW {0:0} {2} | HIGH {1:0} {2}   (Önerilen: {3:0} {2})",
                    rt.RoundtripLowBaseYr, rt.RoundtripHighBaseYr, rt.Currency, rt.RoundtripRecommendedBaseYr),
                Color.FromArgb(74, 222, 128), true, 9f);
            AppendRtbLine(_rtbWizardDetailCommentary,
                string.Format(CultureInfo.InvariantCulture, "   • Kaynak: {0}  |  Bacak Sayısı: {1} (Tek parça toplam vergisiz öneri)",
                    !string.IsNullOrWhiteSpace(rt.ManualReferenceSummary) ? rt.ManualReferenceSummary : "Yield Modeli",
                    Math.Max(1, legs.Count)),
                Color.FromArgb(203, 213, 225), false, 8.5f);

            // 2. KAPASİTE & DOLULUK (BACAK ÖZETİ)
            AppendRtbLine(_rtbWizardDetailCommentary, "2. KAPASİTE & DOLULUK", Color.FromArgb(56, 189, 248), true, 8.75f);
            foreach (FareWizardAnalysisResult leg in legs)
            {
                if (leg == null) continue;
                int capShow = leg.PastRealCapacity > 0 ? leg.PastRealCapacity : (leg.ForwardRealCapacity > 0 ? leg.ForwardRealCapacity : leg.AircraftCapacity);
                List<string> metrics = new List<string>();
                metrics.Add(string.Format(CultureInfo.InvariantCulture, "Kap:{0} (%{1:0})", capShow, leg.CabinBlockSharePct));
                if (leg.HasPastDailyMatch)
                    metrics.Add(string.Format(CultureInfo.InvariantCulture, "Geçmiş Gün: %{0:0} LF, {1:0} {2}", leg.PastDailyLfPct, leg.PastDailyUnitRev, leg.Currency));
                else if (leg.HasPastMonthlyMatch)
                    metrics.Add(string.Format(CultureInfo.InvariantCulture, "Geçmiş Ay ({0}): %{1:0} LF, {2:0} {3}", leg.PastMonthlyMatchedYm, leg.PastMonthlyAvgLfPct, leg.PastMonthlyAvgUnitRev, leg.Currency));
                if (leg.HasForwardDailyMatch)
                    metrics.Add(string.Format(CultureInfo.InvariantCulture, "İleri: %{0:0} LF ({1} boş)", leg.ForwardDailyLfPct, leg.ForwardDailyRemainingSeats));
                else if (leg.HasForwardMonthlyMatch)
                    metrics.Add(string.Format(CultureInfo.InvariantCulture, "İleri Ay: %{0:0} LF", leg.ForwardMonthlyAvgLfPct));
                metrics.Add(leg.DisplacedRetailSeats > 0
                    ? string.Format(CultureInfo.InvariantCulture, "İkame: {0} PAX", leg.DisplacedRetailSeats)
                    : "İkame yok");

                AppendRtbLine(_rtbWizardDetailCommentary,
                    string.Format(CultureInfo.InvariantCulture, "   • [{0} • {1} ({2})]: {3}",
                        leg.MarketSemiRoute, leg.FlightDateText, leg.RequestedDayOfWeekName, string.Join(" | ", metrics.ToArray())),
                    Color.FromArgb(226, 232, 240), false, 8.4f);
            }

            // 3. GEÇMİŞ KIYAS & MANUEL REFERANS
            AppendRtbLine(_rtbWizardDetailCommentary, "3. GEÇMİŞ KIYAS & MANUEL REFERANS", Color.FromArgb(56, 189, 248), true, 8.75f);
            FareWizardAnalysisResult refLeg = legs.FirstOrDefault(x => x != null && !string.IsNullOrWhiteSpace(x.ManualReferenceAnchorNote));
            if (refLeg != null)
            {
                AppendRtbLine(_rtbWizardDetailCommentary, "   • ⭐ Manuel Series Ref: " + refLeg.ManualReferenceAnchorNote, Color.FromArgb(252, 211, 77), true, 8.5f);

                HashSet<string> seenRefKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                int shownManual = 0;
                foreach (FareWizardAnalysisResult leg in legs)
                {
                    if (leg == null || leg.MatchedManualReferenceFares == null) continue;
                    foreach (PastGivenGroupFareRow mg in leg.MatchedManualReferenceFares)
                    {
                        if (mg == null || shownManual >= 5) continue;
                        string fullR = !string.IsNullOrWhiteSpace(mg.FullRequestRoutes) ? mg.FullRequestRoutes : mg.MarketSemiRoute;
                        double totalFare = mg.JourneyBaseYrTotal > 0 ? mg.JourneyBaseYrTotal : mg.NetBaseYrUnitFare;
                        string dedupKey = (mg.RequestNo ?? "") + "|" + (mg.AgencyName ?? "") + "|" + fullR + "|" + Math.Round(totalFare, 0).ToString(CultureInfo.InvariantCulture);
                        if (!seenRefKeys.Add(dedupKey)) continue;
                        shownManual++;
                        AppendRtbLine(_rtbWizardDetailCommentary,
                            string.Format(CultureInfo.InvariantCulture, "      ↳ [{0}] {1} | {2} | {3} PAX | Toplam Base+YR: {4:0} {5}",
                                mg.FlightDateText, mg.AgencyName, fullR, mg.PaxCount, totalFare, mg.Currency),
                            Color.FromArgb(254, 240, 138), false, 8f);
                    }
                }
            }
            else
            {
                AppendRtbLine(_rtbWizardDetailCommentary, "   • Manuel Series Ref: Bu parkurda yüklü manuel Series kaydı yok", Color.FromArgb(203, 213, 225), false, 8.4f);
            }

            int totalPoolMatches = legs.Sum(x => x != null && x.MatchedPastGivenFares != null ? x.MatchedPastGivenFares.Count : 0);
            int totalDowMatches = legs.Sum(x => x != null ? x.PastDowGivenFaresCount : 0);
            int totalFutMatches = legs.Sum(x => x != null && x.MatchedFutureGivenFares != null ? x.MatchedFutureGivenFares.Count : 0);
            if (totalPoolMatches > 0 || totalDowMatches > 0 || totalFutMatches > 0)
            {
                AppendRtbLine(_rtbWizardDetailCommentary,
                    string.Format(CultureInfo.InvariantCulture, "   • Havuz & DOW Kıyas: Genel Havuz {0} eşleşme | Aynı Gün (DOW) {1} talep | İleri Tarih {2} talep",
                        totalPoolMatches, totalDowMatches, totalFutMatches),
                    Color.FromArgb(203, 213, 225), false, 8.4f);
            }

            // 4. PEAK, BAYRAM & NOTLAR
            AppendRtbLine(_rtbWizardDetailCommentary, "4. PEAK, BAYRAM & NOTLAR", Color.FromArgb(56, 189, 248), true, 8.75f);
            List<string> rtWarnings = new List<string>();
            foreach (FareWizardAnalysisResult leg in legs)
            {
                if (leg == null) continue;
                if (leg.IsReligiousHolidayRequest && !string.IsNullOrWhiteSpace(leg.HolidayMovementPredictionNote))
                {
                    rtWarnings.Add(string.Format(CultureInfo.InvariantCulture, "[{0}] Bayram: {1} (Kıyas: {2})",
                        leg.MarketSemiRoute, leg.HolidayMovementPredictionNote, leg.ShiftedPastHolidayWindowText));
                }
                else if (leg.PastCalendarDateWasHolidayWarning && !string.IsNullOrWhiteSpace(leg.PastCalendarDateHolidayWarningText))
                {
                    rtWarnings.Add(string.Format(CultureInfo.InvariantCulture, "[{0}] Bayram Kayması: {1}",
                        leg.MarketSemiRoute, leg.PastCalendarDateHolidayWarningText));
                }
                if (leg.IsPeakDate && !string.IsNullOrWhiteSpace(leg.PeakReason))
                {
                    rtWarnings.Add(string.Format(CultureInfo.InvariantCulture, "[{0} {1}] Peak: {2}",
                        leg.MarketSemiRoute, leg.FlightDateText, leg.PeakReason));
                }
                if (leg.HasForwardDailyMatch && leg.PostGroupProjectedLfPct > 100.0)
                {
                    rtWarnings.Add(string.Format(CultureInfo.InvariantCulture, "[{0}] Kritik Kapasite: Grup sonrası doluluk %{1:0}",
                        leg.MarketSemiRoute, leg.PostGroupProjectedLfPct));
                }
            }

            if (rtWarnings.Count == 0)
            {
                AppendRtbLine(_rtbWizardDetailCommentary, "   • Normal sezon — Peak, bayram kayması veya kapasite aşımı uyarısı yok.", Color.FromArgb(203, 213, 225), false, 8.4f);
            }
            else
            {
                foreach (string w in rtWarnings.Distinct(StringComparer.OrdinalIgnoreCase))
                    AppendRtbLine(_rtbWizardDetailCommentary, "   • " + w, Color.FromArgb(252, 165, 165), true, 8.4f);
            }

            _rtbWizardDetailCommentary.SelectionStart = 0;
            _rtbWizardDetailCommentary.ScrollToCaret();
        }

        private static void AppendRtbLine(RichTextBox rtb, string text, Color color, bool bold, float fontSize)
        {
            if (rtb == null) return;
            rtb.SelectionStart = rtb.TextLength;
            rtb.SelectionLength = 0;
            rtb.SelectionColor = color;
            rtb.SelectionFont = new Font("Segoe UI", fontSize, bold ? FontStyle.Bold : FontStyle.Regular);
            rtb.AppendText((text ?? "") + "\n");
        }

        private static void AppendStyledLegCommentary(RichTextBox rtb, FareWizardAnalysisResult r)
        {
            if (rtb == null || r == null) return;

            string header = string.Format(CultureInfo.InvariantCulture,
                "BACAK #{0}  •  {1} (Talep: {2})  •  {3} ({4})  •  {5}  •  {6} PAX",
                r.RowNumber, r.MarketSemiRoute, !string.IsNullOrWhiteSpace(r.FullJourneyRoutes) ? r.FullJourneyRoutes : r.MarketSemiRoute,
                r.FlightDateText, r.RequestedDayOfWeekName, r.AgencyName, r.RequestedPax);
            AppendRtbLine(rtb, header, Color.White, true, 9.25f);
            AppendRtbLine(rtb, "──────────────────────────────────────────────────────────────────────────────────", Color.FromArgb(51, 82, 122), false, 8f);

            string[] commLines = (r.YieldCommentary ?? "").Split(new char[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            int currentSection = 0;
            foreach (string rawLine in commLines)
            {
                string trimmed = rawLine.Trim();
                if (string.IsNullOrEmpty(trimmed)) continue;

                if (trimmed.StartsWith("1. ")) { currentSection = 1; AppendRtbLine(rtb, trimmed, Color.FromArgb(56, 189, 248), true, 8.75f); }
                else if (trimmed.StartsWith("2. ")) { currentSection = 2; AppendRtbLine(rtb, trimmed, Color.FromArgb(56, 189, 248), true, 8.75f); }
                else if (trimmed.StartsWith("3. ")) { currentSection = 3; AppendRtbLine(rtb, trimmed, Color.FromArgb(56, 189, 248), true, 8.75f); }
                else if (trimmed.StartsWith("4. ")) { currentSection = 4; AppendRtbLine(rtb, trimmed, Color.FromArgb(56, 189, 248), true, 8.75f); }
                else
                {
                    Color lineColor = Color.FromArgb(226, 232, 240);
                    bool lineBold = false;
                    if (currentSection == 1 && trimmed.IndexOf("Base+YR", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        lineColor = Color.FromArgb(74, 222, 128);
                        lineBold = true;
                    }
                    else if (trimmed.Contains("⭐ Manuel Series Ref:"))
                    {
                        lineColor = Color.FromArgb(252, 211, 77);
                        lineBold = true;
                    }
                    else if (currentSection == 4 && (trimmed.Contains("Peak") || trimmed.Contains("Bayram") || trimmed.Contains("Kritik")))
                    {
                        lineColor = Color.FromArgb(252, 165, 165);
                        lineBold = true;
                    }
                    AppendRtbLine(rtb, "   " + trimmed, lineColor, lineBold, 8.5f);
                }

                // 3. bölümde eşleşen en ilgili Manuel Series kayıtlarını Total Base+YR olarak göster
                if (currentSection == 3 && trimmed.Contains("⭐ Manuel Series Ref:") &&
                    r.MatchedManualReferenceFares != null && r.MatchedManualReferenceFares.Count > 0)
                {
                    HashSet<string> seenKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    int shown = 0;
                    foreach (PastGivenGroupFareRow mg in r.MatchedManualReferenceFares)
                    {
                        if (mg == null || shown >= 4) continue;
                        string fullR = !string.IsNullOrWhiteSpace(mg.FullRequestRoutes) ? mg.FullRequestRoutes : mg.MarketSemiRoute;
                        double totFare = mg.JourneyBaseYrTotal > 0 ? mg.JourneyBaseYrTotal : mg.NetBaseYrUnitFare;
                        string key = (mg.RequestNo ?? "") + "|" + (mg.AgencyName ?? "") + "|" + fullR + "|" + Math.Round(totFare, 0).ToString(CultureInfo.InvariantCulture);
                        if (!seenKeys.Add(key)) continue;
                        shown++;
                        AppendRtbLine(rtb,
                            string.Format(CultureInfo.InvariantCulture, "      ↳ [{0}] {1} | {2} | {3} PAX | Toplam Base+YR: {4:0} {5}",
                                mg.FlightDateText, mg.AgencyName, fullR, mg.PaxCount, totFare, mg.Currency),
                            Color.FromArgb(254, 240, 138), false, 8f);
                    }
                }
            }
        }

        private void RefreshPastGivenFaresPoolListView()
        {
            if (_lvWizardPastGivenFares == null) return;

            string q = (_txtWizPoolSearch != null ? _txtWizPoolSearch.Text : "").Trim().ToUpperInvariant();
            int srcIdx = _cmbWizPoolSourceFilter != null ? _cmbWizPoolSourceFilter.SelectedIndex : 0;
            int catIdx = _cmbWizPoolCategoryFilter != null ? _cmbWizPoolCategoryFilter.SelectedIndex : 0;
            int perIdx = _cmbWizPoolPeriodFilter != null ? _cmbWizPoolPeriodFilter.SelectedIndex : 0;
            int curYear = DateTime.Today.Year;

            List<PastGivenGroupFareRow> manualSource = _wizManualSeriesRefs ?? new List<PastGivenGroupFareRow>();
            List<PastGivenGroupFareRow> poolSource = _wizPastGivenFares ?? new List<PastGivenGroupFareRow>();

            List<PastGivenGroupFareRow> activeSource;
            if (srcIdx == 1)
                activeSource = manualSource;
            else if (srcIdx == 2)
                activeSource = poolSource;
            else
                activeSource = GetCombinedGivenFaresForWizard();

            IEnumerable<PastGivenGroupFareRow> query = activeSource.Where(x => x != null);

            if (!string.IsNullOrEmpty(q))
            {
                query = query.Where(x =>
                    (x.MarketSemiRoute ?? "").ToUpperInvariant().Contains(q) ||
                    (x.FullRequestRoutes ?? "").ToUpperInvariant().Contains(q) ||
                    (x.AgencyName ?? "").ToUpperInvariant().Contains(q) ||
                    (x.FlightDateText ?? "").ToUpperInvariant().Contains(q) ||
                    (x.FlightYm ?? "").ToUpperInvariant().Contains(q) ||
                    (x.RequestNo ?? "").ToUpperInvariant().Contains(q) ||
                    (x.ResClass ?? "").ToUpperInvariant().Contains(q) ||
                    (x.SourceLabel ?? "").ToUpperInvariant().Contains(q));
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

                string stCode = g.IsManualReference
                    ? "⭐ MANUEL"
                    : (!string.IsNullOrWhiteSpace(g.Status) ? g.Status.Trim().ToUpperInvariant() : "PC");
                string reqDisplay = !string.IsNullOrWhiteSpace(g.RequestNo)
                    ? g.RequestNo
                    : (g.IsManualReference ? "SERIES-REF" : "");

                ListViewItem lvi = new ListViewItem(reqDisplay);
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

                if (g.IsManualReference)
                {
                    lvi.BackColor = Color.FromArgb(255, 248, 220);
                    lvi.ForeColor = Color.FromArgb(120, 62, 0);
                }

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
                for (int i = 0; i < activeSource.Count; i++)
                {
                    PastGivenGroupFareRow r = activeSource[i];
                    if (r == null) continue;
                    if (!string.IsNullOrEmpty(r.MarketSemiRoute))
                        uniqueRoutes.Add(r.MarketSemiRoute);
                    if (string.Equals(r.GroupCategory, "Seri", StringComparison.OrdinalIgnoreCase))
                        seriCnt++;
                    else if (string.Equals(r.GroupCategory, "Hac/Umre", StringComparison.OrdinalIgnoreCase))
                        hacCnt++;
                }
                int munfCnt = Math.Max(0, activeSource.Count - seriCnt - hacCnt);
                _lblWizPoolSummaryBanner.Text = string.Format(
                    "⭐ Manuel Series Ref: {0:N0} kayıt  |  📚 Genel Havuz: {1:N0} kayıt  |  Gösterilen: {2:N0} ({3} parkur • Seri: {4:N0} • Hac/Umre: {5:N0} • Münferit: {6:N0})",
                    manualSource.Count, poolSource.Count, filtered.Count, uniqueRoutes.Count, seriCnt, hacCnt, munfCnt);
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
                        GetCombinedGivenFaresForWizard(),
                        _wizPastFlights,
                        _wizForwardFlights);

                    if (MessageBox.Show(
                        "4 Sayfalık Karşılaştırmalı Grup Ücreti Çalışma Raporu başarıyla oluşturuldu:\n\n" +
                        "• 1_Onerilen_Total_BaseYR (Önerilen Total Base+YR — Vergisiz)\n" +
                        "• 2_Bacak_Bazli_Ucus_Analizi (Bacak Bazlı LF, Kapasite, DOW, Peak & Analiz Özeti)\n" +
                        "• 3_Grup_Ucretleri_Havuzu (Manuel Series Referansları + Genel Havuz)\n" +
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
                        "{0}\t{1}\t{2}\t{3} PAX\tTotal Base+YR (Vergisiz) LOW: {4:0} | HIGH: {5:0} {6}\tÖnerilen: {7:0} {6}",
                        rt.RefNo, rt.AgencyName, rt.RoundtripRouteCode, rt.PaxCount,
                        rt.RoundtripLowBaseYr, rt.RoundtripHighBaseYr, rt.Currency, rt.RoundtripRecommendedBaseYr);
                    Clipboard.SetText(rtText);
                }
                return;
            }

            if (_lvWizardResults == null || _lvWizardResults.SelectedItems.Count == 0)
                return;

            FareWizardAnalysisResult r = _lvWizardResults.SelectedItems[0].Tag as FareWizardAnalysisResult;
            if (r == null) return;

            double jLow = r.JourneyLowBaseYr > 0 ? r.JourneyLowBaseYr : r.RecommendedLowBaseYr;
            double jHigh = r.JourneyHighBaseYr > 0 ? r.JourneyHighBaseYr : r.RecommendedHighBaseYr;
            double jPrim = r.JourneyPrimaryBaseYr > 0 ? r.JourneyPrimaryBaseYr : r.PrimaryRecommendedBaseYr;
            string text = string.Format(CultureInfo.InvariantCulture,
                "{0}\t{1}\t{2}\t{3} PAX\tTotal Base+YR (Vergisiz) LOW: {4:0} | HIGH: {5:0} {6}\tÖnerilen: {7:0} {6}\t{8}",
                r.AgencyName, !string.IsNullOrWhiteSpace(r.FullJourneyRoutes) ? r.FullJourneyRoutes : r.MarketSemiRoute,
                r.FlightDateText, r.RequestedPax,
                jLow, jHigh, r.Currency, jPrim, r.YieldCommentary);
            Clipboard.SetText(text);
        }

    }
}
