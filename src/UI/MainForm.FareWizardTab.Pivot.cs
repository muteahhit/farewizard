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
        // =====================================================================
        // EXCEL PİVOT TABLO OTOMATİK DÜZENLEME & ŞABLON SİHİRBAZI MODÜLÜ
        // =====================================================================
        private void ShowExcelPivotAutomatorDialog(bool defaultIsForward)
        {
            EnsureWizardCachesLoadedSync();

            List<ExcelPivotTemplate> templates = ExcelPivotAutomator.LoadTemplates();
            List<ExcelPivotTargetInfo> currentTargets = new List<ExcelPivotTargetInfo>();
            List<string> allDiscoveredFields = new List<string>();

            Func<List<string>> getActiveAgencyRoutes = () =>
            {
                if (_wizAgencyRequests == null || _wizAgencyRequests.Count == 0)
                    return new List<string>();
                return _wizAgencyRequests
                    .Where(x => x != null && !string.IsNullOrWhiteSpace(x.MarketSemiRoute))
                    .Select(x => GroupFareWizardEngine.NormalizeMarketSemiRoute(x.MarketSemiRoute))
                    .Where(x => !string.IsNullOrWhiteSpace(x))
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToList();
            };

            Rectangle workArea = Screen.FromControl(this).WorkingArea;
            int dlgWidth = Math.Min(960, Math.Max(780, workArea.Width - 28));
            int dlgHeight = Math.Min(650, Math.Max(540, workArea.Height - 28));

            using (Form dlg = new Form())
            {
                dlg.Text = "⚡ Excel Pivot Otomatik Düzenleyici & Veri Çekme Modülü";
                dlg.Size = new Size(dlgWidth, dlgHeight);
                dlg.MinimumSize = new Size(Math.Min(780, workArea.Width - 40), Math.Min(520, workArea.Height - 40));
                dlg.StartPosition = FormStartPosition.CenterParent;
                dlg.BackColor = BrandIce;
                dlg.Font = new Font("Segoe UI", 8.25f, FontStyle.Regular);
                dlg.ShowIcon = false;
                dlg.MaximizeBox = true;

                // Ana Dikey İskelet (TableLayoutPanel: %100 Ekran Uyumlu, Taşma/Kayma Yapmaz)
                TableLayoutPanel rootLayout = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    ColumnCount = 1,
                    RowCount = 4,
                    Padding = new Padding(8, 6, 8, 6),
                    BackColor = BrandIce
                };
                rootLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
                rootLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 106f)); // 1. Kaynak Excel & Hedef Havuz
                rootLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 92f));  // 2. Akıllı Tarih & Talep Gün/Ay Tuşları
                rootLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));  // 3. Şablon & 4 Alan Kutucuğu
                rootLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 50f));  // 4. Alt Çalıştırma Barı

                // -----------------------------------------------------------------
                // BÖLÜM 1: KAYNAK EXCEL PİVOT TABLOSU & HEDEF SİHİRBAZ VERİ HAVUZU
                // -----------------------------------------------------------------
                Panel topCard = CreateStyledCard(DockStyle.Fill, 100);
                topCard.Margin = new Padding(0, 0, 0, 4);
                AddCardHeader(topCard, "1. KAYNAK EXCEL PİVOT TABLOSU & HEDEF VERİ HAVUZU SEÇİMİ", true);

                TableLayoutPanel topGrid = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    Padding = new Padding(8, 30, 8, 4),
                    ColumnCount = 5,
                    RowCount = 2,
                    BackColor = Color.Transparent
                };
                topGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 130f));
                topGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 58f));
                topGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 42f));
                topGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 148f));
                topGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 165f));
                topGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, 30f));
                topGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, 30f));

                Label lblTargetDataset = new Label
                {
                    Text = "Hedef Veri Havuzu:",
                    Dock = DockStyle.Fill,
                    TextAlign = ContentAlignment.MiddleLeft,
                    Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                    ForeColor = BrandNavy
                };

                ComboBox cmbTargetDataset = new ComboBox
                {
                    Dock = DockStyle.Fill,
                    Margin = new Padding(2, 3, 6, 3),
                    DropDownStyle = ComboBoxStyle.DropDownList,
                    Font = new Font("Segoe UI", 8.25f, FontStyle.Bold)
                };
                cmbTargetDataset.Items.Add("📊 1A. Geçmiş Yıllar Gerçekleşmiş Uçuş Raporu (PAST)");
                cmbTargetDataset.Items.Add("📈 1B. İleri Tarihli Uçuşlar Raporu (FORWARD)");
                cmbTargetDataset.SelectedIndex = defaultIsForward ? 1 : 0;

                CheckBox chkAppendMode = new CheckBox
                {
                    Text = "➕ Mevcut Havuza Ekle (Append)",
                    Dock = DockStyle.Fill,
                    Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                    ForeColor = BrandNavy
                };

                Button btnScanOpenExcel = new Button
                {
                    Text = "🔍 Açık Excel'i Yenile",
                    Dock = DockStyle.Fill,
                    Margin = new Padding(3, 2, 3, 2),
                    BackColor = BrandNavy,
                    ForeColor = Color.White,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 7.75f, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                btnScanOpenExcel.FlatAppearance.BorderSize = 0;

                Button btnPickExcelFile = new Button
                {
                    Text = "📂 Dosyadan Seç (.xlsx)",
                    Dock = DockStyle.Fill,
                    Margin = new Padding(3, 2, 0, 2),
                    BackColor = Color.FromArgb(14, 116, 144),
                    ForeColor = Color.White,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 7.75f, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                btnPickExcelFile.FlatAppearance.BorderSize = 0;

                Label lblExcelPivot = new Label
                {
                    Text = "Açık Excel / Pivot:",
                    Dock = DockStyle.Fill,
                    TextAlign = ContentAlignment.MiddleLeft,
                    Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                    ForeColor = BrandNavy
                };

                ComboBox cmbExcelTargets = new ComboBox
                {
                    Dock = DockStyle.Fill,
                    Margin = new Padding(2, 3, 6, 3),
                    DropDownStyle = ComboBoxStyle.DropDownList,
                    Font = new Font("Segoe UI", 8.25f, FontStyle.Regular)
                };
                topGrid.SetColumnSpan(cmbExcelTargets, 2);

                Button btnCaptureFromExcel = new Button
                {
                    Text = "📥 Mevcut Düzeni Çek",
                    Dock = DockStyle.Fill,
                    Margin = new Padding(3, 2, 3, 2),
                    BackColor = Color.FromArgb(238, 242, 255),
                    ForeColor = Color.FromArgb(79, 70, 229),
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 7.75f, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                btnCaptureFromExcel.FlatAppearance.BorderColor = Color.FromArgb(165, 180, 252);
                btnCaptureFromExcel.FlatAppearance.BorderSize = 1;
                _toolTip.SetToolTip(btnCaptureFromExcel, "Seçili Excel Pivotunun o anki Filtre, Satır, Sütun ve Değer alanlarını şablon kutucuklarına otomatik çeker.");

                Button btnScanFieldsOnly = new Button
                {
                    Text = "📋 Alanları Listele",
                    Dock = DockStyle.Fill,
                    Margin = new Padding(3, 2, 0, 2),
                    BackColor = Color.FromArgb(240, 253, 244),
                    ForeColor = Color.FromArgb(21, 128, 61),
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 7.75f, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                btnScanFieldsOnly.FlatAppearance.BorderColor = Color.FromArgb(134, 239, 172);
                btnScanFieldsOnly.FlatAppearance.BorderSize = 1;

                topGrid.Controls.Add(lblTargetDataset, 0, 0);
                topGrid.Controls.Add(cmbTargetDataset, 1, 0);
                topGrid.Controls.Add(chkAppendMode, 2, 0);
                topGrid.Controls.Add(btnScanOpenExcel, 3, 0);
                topGrid.Controls.Add(btnPickExcelFile, 4, 0);

                topGrid.Controls.Add(lblExcelPivot, 0, 1);
                topGrid.Controls.Add(cmbExcelTargets, 1, 1);
                topGrid.Controls.Add(btnCaptureFromExcel, 3, 1);
                topGrid.Controls.Add(btnScanFieldsOnly, 4, 1);

                topCard.Controls.Add(topGrid);

                // -----------------------------------------------------------------
                // BÖLÜM 2: AKILLI TARİH & TALEP EXCEL'İ FİLTRELEME KISAYOLLARI
                // (Geçmiş: Otomatik Son 1 Yıl | İleri: Talep Excel'indeki Gün ve Aylar Tuşu)
                // -----------------------------------------------------------------
                Panel smartCard = CreateStyledCard(DockStyle.Fill, 88);
                smartCard.Margin = new Padding(0, 0, 0, 4);
                AddCardHeader(smartCard, "2. AKILLI TARİH & TALEP EXCEL'İ FİLTRELEME SEÇENEKLERİ (GEÇMİŞ SON 1 YIL • İLERİ TALEP GÜN & AYLARI)", false);

                TableLayoutPanel smartGrid = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    Padding = new Padding(8, 29, 8, 4),
                    ColumnCount = 2,
                    RowCount = 2,
                    BackColor = Color.Transparent
                };
                smartGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 48f));
                smartGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 52f));
                smartGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, 27f));
                smartGrid.RowStyles.Add(new RowStyle(SizeType.Absolute, 25f));

                DateTime oneYearAgo = DateTime.Today.AddYears(-1);
                CheckBox chkPastLastOneYear = new CheckBox
                {
                    Text = string.Format("☑ Geçmiş Veride Otomatik Son 1 Yılı Al ({0:dd.MM.yyyy} ➔ {1:dd.MM.yyyy})", oneYearAgo, DateTime.Today),
                    Dock = DockStyle.Fill,
                    Checked = true,
                    Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                    ForeColor = BrandNavy
                };

                FlowLayoutPanel flpForwardBtnRow = new FlowLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    FlowDirection = FlowDirection.LeftToRight,
                    WrapContents = false,
                    Margin = new Padding(0)
                };

                Button btnApplyAgencyDatesAndMonths = new Button
                {
                    Text = "🎯 İleri Veri: Talep Excel'indeki Gün ve Ayları Getir / Filtrele",
                    Size = new Size(340, 25),
                    Margin = new Padding(0, 0, 6, 0),
                    BackColor = Color.FromArgb(217, 119, 6),
                    ForeColor = Color.White,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 7.85f, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                btnApplyAgencyDatesAndMonths.FlatAppearance.BorderSize = 0;

                Button btnApplyPastOneYearNow = new Button
                {
                    Text = "📅 Geçmiş: Son 1 Yıl Yaz",
                    Size = new Size(140, 25),
                    Margin = new Padding(0),
                    BackColor = Color.FromArgb(238, 242, 255),
                    ForeColor = BrandNavy,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 7.5f, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                btnApplyPastOneYearNow.FlatAppearance.BorderColor = BrandSky;
                btnApplyPastOneYearNow.FlatAppearance.BorderSize = 1;

                flpForwardBtnRow.Controls.Add(btnApplyAgencyDatesAndMonths);
                flpForwardBtnRow.Controls.Add(btnApplyPastOneYearNow);

                CheckBox chkFilterAgencyRoutes = new CheckBox
                {
                    Text = "☑ Sadece Talepteki Parkurları Filtrele",
                    Dock = DockStyle.Fill,
                    Checked = false,
                    Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                    ForeColor = Color.FromArgb(14, 98, 45)
                };

                FlowLayoutPanel flpForwardChecks = new FlowLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    FlowDirection = FlowDirection.LeftToRight,
                    WrapContents = false,
                    Margin = new Padding(0)
                };

                CheckBox chkForwardAgencyDates = new CheckBox
                {
                    Text = "☑ İleri Veride Talep Gün & Aylarını Filtrele",
                    AutoSize = true,
                    Checked = defaultIsForward,
                    Margin = new Padding(0, 3, 10, 0),
                    Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                    ForeColor = Color.FromArgb(180, 83, 9)
                };

                CheckBox chkForwardStrictDaysOnly = new CheckBox
                {
                    Text = "Sadece Talep Günleri (Aylık Ort. Hariç)",
                    AutoSize = true,
                    Checked = false,
                    Margin = new Padding(0, 3, 0, 0),
                    Font = new Font("Segoe UI", 7.75f, FontStyle.Regular),
                    ForeColor = BrandTextMuted
                };

                flpForwardChecks.Controls.Add(chkForwardAgencyDates);
                flpForwardChecks.Controls.Add(chkForwardStrictDaysOnly);

                smartGrid.Controls.Add(chkPastLastOneYear, 0, 0);
                smartGrid.Controls.Add(flpForwardBtnRow, 1, 0);
                smartGrid.Controls.Add(chkFilterAgencyRoutes, 0, 1);
                smartGrid.Controls.Add(flpForwardChecks, 1, 1);

                smartCard.Controls.Add(smartGrid);

                // -----------------------------------------------------------------
                // BÖLÜM 3: ŞABLON YÖNETİMİ + SOL ALAN LİSTESİ + SAĞ 4 KUTUCUK
                // -----------------------------------------------------------------
                Panel midCard = CreateStyledCard(DockStyle.Fill, 320);
                midCard.Margin = new Padding(0, 0, 0, 4);
                AddCardHeader(midCard, "3. PİVOT ŞABLONU & FİLTRE / SATIR / SÜTUN / DEĞER KUTUCUKLARI", true);

                TableLayoutPanel midLayout = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    Padding = new Padding(8, 30, 8, 6),
                    ColumnCount = 1,
                    RowCount = 2,
                    BackColor = Color.Transparent
                };
                midLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
                midLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 32f));
                midLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

                // 3A. Şablon Seçim ve Kayıt Satırı
                TableLayoutPanel tplBar = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    ColumnCount = 7,
                    RowCount = 1,
                    Margin = new Padding(0)
                };
                tplBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 86f));
                tplBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 52f));
                tplBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 72f));
                tplBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 48f));
                tplBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 118f));
                tplBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 58f));
                tplBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 36f));
                tplBar.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

                Label lblSavedTpl = new Label
                {
                    Text = "Kayıtlı Şablon:",
                    Dock = DockStyle.Fill,
                    TextAlign = ContentAlignment.MiddleLeft,
                    Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                    ForeColor = BrandNavy
                };

                ComboBox cmbTemplates = new ComboBox
                {
                    Dock = DockStyle.Fill,
                    Margin = new Padding(2, 3, 6, 3),
                    DropDownStyle = ComboBoxStyle.DropDownList,
                    Font = new Font("Segoe UI", 8f, FontStyle.Bold)
                };

                Label lblTplName = new Label
                {
                    Text = "Şablon Adı:",
                    Dock = DockStyle.Fill,
                    TextAlign = ContentAlignment.MiddleLeft,
                    Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                    ForeColor = BrandNavy
                };

                TextBox txtTemplateName = new TextBox
                {
                    Dock = DockStyle.Fill,
                    Margin = new Padding(2, 4, 6, 3),
                    Font = new Font("Segoe UI", 8.25f, FontStyle.Regular)
                };

                Button btnSaveTemplate = new Button
                {
                    Text = "💾 Kaydet",
                    Dock = DockStyle.Fill,
                    Margin = new Padding(2, 2, 2, 2),
                    BackColor = Color.FromArgb(14, 138, 62),
                    ForeColor = Color.White,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 7.85f, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                btnSaveTemplate.FlatAppearance.BorderSize = 0;

                Button btnDeleteTemplate = new Button
                {
                    Text = "🗑 Sil",
                    Dock = DockStyle.Fill,
                    Margin = new Padding(2, 2, 2, 2),
                    BackColor = Color.FromArgb(254, 226, 226),
                    ForeColor = Color.FromArgb(185, 28, 28),
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 7.85f, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                btnDeleteTemplate.FlatAppearance.BorderSize = 0;

                Button btnResetDefaults = new Button
                {
                    Text = "↺",
                    Dock = DockStyle.Fill,
                    Margin = new Padding(2, 2, 0, 2),
                    BackColor = Color.FromArgb(241, 245, 249),
                    ForeColor = BrandNavy,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                btnResetDefaults.FlatAppearance.BorderSize = 0;
                _toolTip.SetToolTip(btnResetDefaults, "Varsayılan Geçmiş ve İleri Veri şablonlarını geri yükle");

                tplBar.Controls.Add(lblSavedTpl, 0, 0);
                tplBar.Controls.Add(cmbTemplates, 1, 0);
                tplBar.Controls.Add(lblTplName, 2, 0);
                tplBar.Controls.Add(txtTemplateName, 3, 0);
                tplBar.Controls.Add(btnSaveTemplate, 4, 0);
                tplBar.Controls.Add(btnDeleteTemplate, 5, 0);
                tplBar.Controls.Add(btnResetDefaults, 6, 0);

                // 3B. Alt Gövde: Sol Alan Listesi (%29) + Sağ 4 Bölme (%71)
                TableLayoutPanel workspaceSplit = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    ColumnCount = 2,
                    RowCount = 1,
                    Margin = new Padding(0, 2, 0, 0)
                };
                workspaceSplit.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 29f));
                workspaceSplit.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 71f));
                workspaceSplit.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

                // Sol Panel: Mevcut Pivot Alanları Tarayıcısı
                TableLayoutPanel leftFieldsPanel = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    ColumnCount = 2,
                    RowCount = 6,
                    Margin = new Padding(0, 2, 6, 2),
                    Padding = new Padding(4),
                    BackColor = Color.FromArgb(248, 250, 252),
                    CellBorderStyle = TableLayoutPanelCellBorderStyle.None
                };
                leftFieldsPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));
                leftFieldsPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));
                leftFieldsPanel.RowStyles.Add(new RowStyle(SizeType.Absolute, 18f));
                leftFieldsPanel.RowStyles.Add(new RowStyle(SizeType.Absolute, 26f));
                leftFieldsPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
                leftFieldsPanel.RowStyles.Add(new RowStyle(SizeType.Absolute, 27f));
                leftFieldsPanel.RowStyles.Add(new RowStyle(SizeType.Absolute, 27f));
                leftFieldsPanel.RowStyles.Add(new RowStyle(SizeType.Absolute, 22f));

                Label lblAvailHeader = new Label
                {
                    Text = "📋 Pivot / Küp Alanları (Seç & Ekle):",
                    Dock = DockStyle.Fill,
                    Font = new Font("Segoe UI", 7.85f, FontStyle.Bold),
                    ForeColor = BrandNavy
                };
                leftFieldsPanel.SetColumnSpan(lblAvailHeader, 2);

                TextBox txtFieldSearch = new TextBox
                {
                    Dock = DockStyle.Fill,
                    Margin = new Padding(1, 2, 1, 2),
                    Font = new Font("Segoe UI", 8f)
                };
                leftFieldsPanel.SetColumnSpan(txtFieldSearch, 2);

                ListBox lstAvailableFields = new ListBox
                {
                    Dock = DockStyle.Fill,
                    Margin = new Padding(1, 2, 1, 2),
                    Font = new Font("Consolas", 8.25f),
                    IntegralHeight = false
                };
                leftFieldsPanel.SetColumnSpan(lstAvailableFields, 2);

                Button btnAddFilter = CreateUtilityButton("+ Filtreye Ekle", 0, 0, 100);
                btnAddFilter.Dock = DockStyle.Fill;
                btnAddFilter.Margin = new Padding(1, 1, 2, 1);

                Button btnAddRow = CreateUtilityButton("+ Satıra Ekle", 0, 0, 100);
                btnAddRow.Dock = DockStyle.Fill;
                btnAddRow.Margin = new Padding(2, 1, 1, 1);

                Button btnAddCol = CreateUtilityButton("+ Sütuna Ekle", 0, 0, 100);
                btnAddCol.Dock = DockStyle.Fill;
                btnAddCol.Margin = new Padding(1, 1, 2, 1);

                Button btnAddVal = CreateUtilityButton("+ Değere Ekle", 0, 0, 100);
                btnAddVal.Dock = DockStyle.Fill;
                btnAddVal.Margin = new Padding(2, 1, 1, 1);

                CheckBox chkTabularRepeat = new CheckBox
                {
                    Text = "Tabular & Tekrar",
                    Dock = DockStyle.Fill,
                    Checked = true,
                    Font = new Font("Segoe UI", 7.5f, FontStyle.Bold),
                    ForeColor = BrandNavy
                };

                CheckBox chkDisableSubtotals = new CheckBox
                {
                    Text = "Ara Toplam Kapat",
                    Dock = DockStyle.Fill,
                    Checked = true,
                    Font = new Font("Segoe UI", 7.5f, FontStyle.Bold),
                    ForeColor = BrandNavy
                };

                leftFieldsPanel.Controls.Add(lblAvailHeader, 0, 0);
                leftFieldsPanel.Controls.Add(txtFieldSearch, 0, 1);
                leftFieldsPanel.Controls.Add(lstAvailableFields, 0, 2);
                leftFieldsPanel.Controls.Add(btnAddFilter, 0, 3);
                leftFieldsPanel.Controls.Add(btnAddRow, 1, 3);
                leftFieldsPanel.Controls.Add(btnAddCol, 0, 4);
                leftFieldsPanel.Controls.Add(btnAddVal, 1, 4);
                leftFieldsPanel.Controls.Add(chkTabularRepeat, 0, 5);
                leftFieldsPanel.Controls.Add(chkDisableSubtotals, 1, 5);

                // Sağ Panel: 2x2 Grid (Filtreler, Sütunlar, Satırlar, Değerler)
                TableLayoutPanel gridEditors = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    ColumnCount = 2,
                    RowCount = 2,
                    Margin = new Padding(0),
                    BackColor = Color.Transparent
                };
                gridEditors.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));
                gridEditors.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));
                gridEditors.RowStyles.Add(new RowStyle(SizeType.Percent, 46f));
                gridEditors.RowStyles.Add(new RowStyle(SizeType.Percent, 54f));

                TextBox txtFilters, txtColumns, txtRows, txtValues;
                Panel boxFilters = CreatePivotZoneEditorBox(
                    "🔍 1. FİLTRELER (PageFields) — Örn: FLIGHT_YM=2026-05",
                    "Her satıra 1 alan. Değer seçmek için ALAN=Değer1,Değer2 yazın.",
                    out txtFilters);
                Panel boxColumns = CreatePivotZoneEditorBox(
                    "📊 2. SÜTUNLAR (ColumnFields) — (İsteğe Bağlı)",
                    "Genellikle boş bırakılır (Values otomatik sütun olur).",
                    out txtColumns);
                Panel boxRows = CreatePivotZoneEditorBox(
                    "📑 3. SATIRLAR (RowFields) — Parkur, Ay, Tarih",
                    "Örn: MARKET_SEMIROUTE / PARKUR, FLIGHT_YM, FLIGHT_YMD",
                    out txtRows);
                Panel boxValues = CreatePivotZoneEditorBox(
                    "🔢 4. DEĞERLER (Values) — CAP, CYCLE, PAX, LF, UNIT_REV",
                    "Toplam için SUM:Alan, Ortalama için AVG:Alan yazabilirsiniz.",
                    out txtValues);

                gridEditors.Controls.Add(boxFilters, 0, 0);
                gridEditors.Controls.Add(boxColumns, 1, 0);
                gridEditors.Controls.Add(boxRows, 0, 1);
                gridEditors.Controls.Add(boxValues, 1, 1);

                workspaceSplit.Controls.Add(leftFieldsPanel, 0, 0);
                workspaceSplit.Controls.Add(gridEditors, 1, 0);

                midLayout.Controls.Add(tplBar, 0, 0);
                midLayout.Controls.Add(workspaceSplit, 0, 1);
                midCard.Controls.Add(midLayout);

                // -----------------------------------------------------------------
                // BÖLÜM 4: ALT ÇALIŞTIRMA BARI
                // -----------------------------------------------------------------
                TableLayoutPanel bottomBar = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    ColumnCount = 3,
                    RowCount = 1,
                    BackColor = Color.White,
                    Padding = new Padding(8, 5, 8, 5),
                    Margin = new Padding(0)
                };
                bottomBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
                bottomBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 235f));
                bottomBar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 275f));
                bottomBar.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

                Label lblStatus = new Label
                {
                    Text = "💡 Açık Excel'deki Pivot Tablonuzu seçip '⚡ Pivotu Otomatik Düzenle & Sihirbaza Yükle' butonuna basın.",
                    Dock = DockStyle.Fill,
                    TextAlign = ContentAlignment.MiddleLeft,
                    Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                    ForeColor = BrandNavy
                };

                Button btnOnlyConfigureExcel = new Button
                {
                    Text = "🔧 Sadece Excel'deki Pivotu Düzenle",
                    Dock = DockStyle.Fill,
                    Margin = new Padding(4, 1, 4, 1),
                    BackColor = Color.FromArgb(24, 90, 188),
                    ForeColor = Color.White,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                btnOnlyConfigureExcel.FlatAppearance.BorderSize = 0;

                Button btnExecuteAndLoadToWizard = new Button
                {
                    Text = "⚡ PİVOTU DÜZENLE & SİHİRBAZA YÜKLE",
                    Dock = DockStyle.Fill,
                    Margin = new Padding(4, 1, 0, 1),
                    BackColor = Color.FromArgb(124, 58, 237),
                    ForeColor = Color.White,
                    FlatStyle = FlatStyle.Flat,
                    Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                    Cursor = Cursors.Hand
                };
                btnExecuteAndLoadToWizard.FlatAppearance.BorderSize = 0;

                bottomBar.Controls.Add(lblStatus, 0, 0);
                bottomBar.Controls.Add(btnOnlyConfigureExcel, 1, 0);
                bottomBar.Controls.Add(btnExecuteAndLoadToWizard, 2, 0);

                rootLayout.Controls.Add(topCard, 0, 0);
                rootLayout.Controls.Add(smartCard, 0, 1);
                rootLayout.Controls.Add(midCard, 0, 2);
                rootLayout.Controls.Add(bottomBar, 0, 3);
                dlg.Controls.Add(rootLayout);

                // -----------------------------------------------------------------
                // OLAY İŞLEYİCİLERİ VE AKILLI TARİH / TALEP FİLTRE FONKSİYONLARI
                // -----------------------------------------------------------------
                Action updateRouteAndDateBadges = () =>
                {
                    List<string> rts = getActiveAgencyRoutes();
                    List<DateTime> reqDates;
                    List<string> reqYms;
                    HashSet<int> reqYmKeys;
                    ExcelPivotAutomator.ExtractAgencyRequestDatesAndMonths(_wizAgencyRequests, out reqDates, out reqYms, out reqYmKeys);

                    if (rts.Count > 0)
                    {
                        chkFilterAgencyRoutes.Text = string.Format("☑ Sadece Talepteki Parkurlar ({0}: {1})",
                            rts.Count,
                            string.Join(", ", rts.Take(4).ToArray()) + (rts.Count > 4 ? "..." : ""));
                    }
                    else
                    {
                        chkFilterAgencyRoutes.Text = "☑ Sadece Talepteki Parkurları Filtrele";
                    }

                    if (reqDates.Count > 0 || reqYms.Count > 0)
                    {
                        chkForwardAgencyDates.Text = string.Format("☑ Talep Gün & Ayları ({0} Ay, {1} Gün)", reqYms.Count, reqDates.Count);
                    }
                    else
                    {
                        chkForwardAgencyDates.Text = "☑ İleri Veride Talep Gün & Aylarını Filtrele";
                    }
                };
                updateRouteAndDateBadges();

                Action refreshAvailableFieldList = () =>
                {
                    string q = (txtFieldSearch.Text ?? "").Trim();
                    lstAvailableFields.BeginUpdate();
                    lstAvailableFields.Items.Clear();
                    foreach (string f in allDiscoveredFields)
                    {
                        if (string.IsNullOrWhiteSpace(q) || f.IndexOf(q, StringComparison.OrdinalIgnoreCase) >= 0)
                            lstAvailableFields.Items.Add(f);
                    }
                    lstAvailableFields.EndUpdate();
                };

                txtFieldSearch.TextChanged += (s, e) => refreshAvailableFieldList();

                Action<TextBox, string> appendLineToBox = (tb, lineText) =>
                {
                    if (string.IsNullOrWhiteSpace(lineText)) return;
                    List<string> lines = SplitMultilineText(tb.Text);
                    string fieldKey = lineText.Split('=')[0].Trim();
                    int existingIdx = lines.FindIndex(x => string.Equals(x.Split('=')[0].Trim(), fieldKey, StringComparison.OrdinalIgnoreCase));
                    if (existingIdx >= 0)
                        lines[existingIdx] = lineText;
                    else
                        lines.Add(lineText);
                    tb.Text = string.Join(Environment.NewLine, lines.ToArray());
                };

                btnAddFilter.Click += (s, e) =>
                {
                    if (lstAvailableFields.SelectedItem != null)
                        appendLineToBox(txtFilters, lstAvailableFields.SelectedItem.ToString());
                };
                btnAddRow.Click += (s, e) =>
                {
                    if (lstAvailableFields.SelectedItem != null)
                        appendLineToBox(txtRows, lstAvailableFields.SelectedItem.ToString());
                };
                btnAddCol.Click += (s, e) =>
                {
                    if (lstAvailableFields.SelectedItem != null)
                        appendLineToBox(txtColumns, lstAvailableFields.SelectedItem.ToString());
                };
                btnAddVal.Click += (s, e) =>
                {
                    if (lstAvailableFields.SelectedItem != null)
                        appendLineToBox(txtValues, lstAvailableFields.SelectedItem.ToString());
                };

                // TUŞ 1: Geçmiş Veri İçin Tam 1 Sene Önce ➔ Bugün Filtresi
                btnApplyPastOneYearNow.Click += (s, e) =>
                {
                    cmbTargetDataset.SelectedIndex = 0;
                    chkPastLastOneYear.Checked = true;

                    DateTime startDt = DateTime.Today.AddYears(-1).Date;
                    DateTime endDt = DateTime.Today.Date;
                    List<string> ymTokens = new List<string>();
                    DateTime curMonth = new DateTime(startDt.Year, startDt.Month, 1);
                    DateTime endMonth = new DateTime(endDt.Year, endDt.Month, 1);
                    while (curMonth <= endMonth)
                    {
                        ymTokens.Add(curMonth.ToString("yyyyMM", CultureInfo.InvariantCulture));
                        curMonth = curMonth.AddMonths(1);
                    }

                    lblStatus.Text = string.Format(
                        "📅 Geçmiş Veri son 1 yıl filtresi aktif: {0:dd.MM.yyyy} ➔ {1:dd.MM.yyyy} ({2} ay).",
                        startDt, endDt, ymTokens.Count);
                };

                // TUŞ 2: İleri Tarihli Veri İçin Talep Excel'indeki Gün ve Ayları Getir / Filtrele
                btnApplyAgencyDatesAndMonths.Click += (s, e) =>
                {
                    if (_wizAgencyRequests == null || _wizAgencyRequests.Count == 0)
                    {
                        if (MessageBox.Show(
                            "Şu an yüklü bir Acente Talep Excel'i bulunmuyor.\n\nTalep Excel'ini şimdi seçip içindeki gün, ay ve parkurları otomatik çekmek ister misiniz?",
                            "Acente Talep Excel'i Seç", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                        {
                            using (OpenFileDialog ofdReq = new OpenFileDialog())
                            {
                                ofdReq.Title = "Acente Grup Talep Excel'ini Seçin (Parkur, PAX, Tarih)";
                                ofdReq.Filter = "Excel ve CSV Dosyaları (*.xlsx;*.csv;*.txt)|*.xlsx;*.csv;*.txt|Tüm Dosyalar (*.*)|*.*";
                                if (ofdReq.ShowDialog(dlg) == DialogResult.OK)
                                {
                                    List<AgencyFareRequestInput> parsedReqs = GroupFareWizardEngine.ParseAgencyRequestFile(ofdReq.FileName);
                                    if (parsedReqs != null && parsedReqs.Count > 0)
                                    {
                                        _lastLoadedAgencyRequestFilePath = ofdReq.FileName;
                                        _wizAgencyRequests = parsedReqs;
                                        RefreshWizardDataStatusLabels();
                                    }
                                }
                            }
                        }
                    }

                    List<DateTime> reqDates;
                    List<string> reqYms;
                    HashSet<int> reqYmKeys;
                    ExcelPivotAutomator.ExtractAgencyRequestDatesAndMonths(_wizAgencyRequests, out reqDates, out reqYms, out reqYmKeys);
                    updateRouteAndDateBadges();

                    if (reqDates.Count == 0 && reqYms.Count == 0)
                    {
                        MessageBox.Show("Yüklü acente taleplerinde geçerli bir uçuş tarihi veya ayı bulunamadı.", "Tarih Bulunamadı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    cmbTargetDataset.SelectedIndex = 1; // İleri Tarihli Veri (FORWARD)
                    chkForwardAgencyDates.Checked = true;
                    chkFilterAgencyRoutes.Checked = true;

                    // Filtre kutusuna da bilgi/filtre satırlarını ekle (kullanıcı görsün ve isterse düzenleyebilsin)
                    List<string> ymCompact = new List<string>();
                    foreach (int ymKey in reqYmKeys.OrderBy(x => x))
                    {
                        int y = ymKey / 100;
                        int m = ymKey % 100;
                        ymCompact.Add(string.Format(CultureInfo.InvariantCulture, "{0:D4}{1:D2}", y, m));
                        ymCompact.Add(string.Format(CultureInfo.InvariantCulture, "{0:D4}-{1:D2}", y, m));
                    }

                    string datesPreview = string.Join(", ", reqDates.Take(8).Select(d => d.ToString("dd.MM.yyyy", CultureInfo.InvariantCulture)).ToArray())
                                          + (reqDates.Count > 8 ? "..." : "");
                    string ymsPreview = string.Join(", ", reqYms.ToArray());

                    lblStatus.Text = string.Format(
                        "🎯 Talep Excel'inden {0} Ay ({1}) ve {2} Gün ({3}) İleri Tarih filtresine tanımlandı!",
                        reqYms.Count, ymsPreview, reqDates.Count, datesPreview);
                };

                Func<ExcelPivotTemplate> buildCurrentTemplateFromUi = () =>
                {
                    return new ExcelPivotTemplate
                    {
                        TemplateName = string.IsNullOrWhiteSpace(txtTemplateName.Text) ? "Özel Pivot Şablonu" : txtTemplateName.Text.Trim(),
                        TargetDataset = cmbTargetDataset.SelectedIndex == 1 ? "FORWARD" : "PAST",
                        FilterSpecs = SplitMultilineText(txtFilters.Text),
                        RowFields = SplitMultilineText(txtRows.Text),
                        ColumnFields = SplitMultilineText(txtColumns.Text),
                        ValueFields = SplitMultilineText(txtValues.Text),
                        TabularAndRepeatLabels = chkTabularRepeat.Checked,
                        DisableSubtotals = chkDisableSubtotals.Checked,
                        FilterToLoadedAgencyRoutes = chkFilterAgencyRoutes.Checked,
                        FilterPastLastOneYear = chkPastLastOneYear.Checked,
                        FilterForwardToAgencyDatesAndMonths = chkForwardAgencyDates.Checked,
                        FilterForwardStrictExactDaysOnly = chkForwardStrictDaysOnly.Checked
                    };
                };

                Action<ExcelPivotTemplate> applyTemplateToUi = (tpl) =>
                {
                    if (tpl == null) return;
                    txtTemplateName.Text = tpl.TemplateName ?? "";
                    bool isFw = string.Equals(tpl.TargetDataset, "FORWARD", StringComparison.OrdinalIgnoreCase);
                    cmbTargetDataset.SelectedIndex = isFw ? 1 : 0;
                    txtFilters.Text = string.Join(Environment.NewLine, (tpl.FilterSpecs ?? new List<string>()).ToArray());
                    txtRows.Text = string.Join(Environment.NewLine, (tpl.RowFields ?? new List<string>()).ToArray());
                    txtColumns.Text = string.Join(Environment.NewLine, (tpl.ColumnFields ?? new List<string>()).ToArray());
                    txtValues.Text = string.Join(Environment.NewLine, (tpl.ValueFields ?? new List<string>()).ToArray());
                    chkTabularRepeat.Checked = tpl.TabularAndRepeatLabels;
                    chkDisableSubtotals.Checked = tpl.DisableSubtotals;
                    chkFilterAgencyRoutes.Checked = tpl.FilterToLoadedAgencyRoutes;
                    chkPastLastOneYear.Checked = isFw ? false : tpl.FilterPastLastOneYear;
                    chkForwardAgencyDates.Checked = isFw ? tpl.FilterForwardToAgencyDatesAndMonths : false;
                    chkForwardStrictDaysOnly.Checked = tpl.FilterForwardStrictExactDaysOnly;
                };

                Action<int> refreshTemplatesCombo = (selectIdx) =>
                {
                    cmbTemplates.Items.Clear();
                    foreach (ExcelPivotTemplate t in templates)
                        cmbTemplates.Items.Add(t.TemplateName);
                    if (cmbTemplates.Items.Count > 0)
                    {
                        int idx = Math.Max(0, Math.Min(selectIdx, cmbTemplates.Items.Count - 1));
                        cmbTemplates.SelectedIndex = idx;
                    }
                };

                cmbTemplates.SelectedIndexChanged += (s, e) =>
                {
                    int idx = cmbTemplates.SelectedIndex;
                    if (idx >= 0 && idx < templates.Count)
                        applyTemplateToUi(templates[idx]);
                };

                cmbTargetDataset.SelectedIndexChanged += (s, e) =>
                {
                    bool isFw = cmbTargetDataset.SelectedIndex == 1;
                    if (!isFw && !chkPastLastOneYear.Checked)
                        chkPastLastOneYear.Checked = true;
                };

                btnSaveTemplate.Click += (s, e) =>
                {
                    ExcelPivotTemplate cur = buildCurrentTemplateFromUi();
                    int existingIdx = templates.FindIndex(x => string.Equals(x.TemplateName, cur.TemplateName, StringComparison.OrdinalIgnoreCase));
                    if (existingIdx >= 0)
                    {
                        templates[existingIdx] = cur;
                        ExcelPivotAutomator.SaveTemplates(templates);
                        refreshTemplatesCombo(existingIdx);
                        lblStatus.Text = "✅ '" + cur.TemplateName + "' şablonu güncellendi.";
                    }
                    else
                    {
                        templates.Add(cur);
                        ExcelPivotAutomator.SaveTemplates(templates);
                        refreshTemplatesCombo(templates.Count - 1);
                        lblStatus.Text = "✅ Yeni şablon kaydedildi: '" + cur.TemplateName + "'.";
                    }
                };

                btnDeleteTemplate.Click += (s, e) =>
                {
                    int idx = cmbTemplates.SelectedIndex;
                    if (idx < 0 || idx >= templates.Count) return;
                    if (templates.Count <= 1)
                    {
                        MessageBox.Show("En az 1 şablon kalmalıdır.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                    string removedName = templates[idx].TemplateName;
                    templates.RemoveAt(idx);
                    ExcelPivotAutomator.SaveTemplates(templates);
                    refreshTemplatesCombo(0);
                    lblStatus.Text = "🗑 '" + removedName + "' şablonu silindi.";
                };

                btnResetDefaults.Click += (s, e) =>
                {
                    if (MessageBox.Show("Varsayılan Geçmiş ve İleri Veri Pivot şablonlarını geri yüklemek istiyor musunuz?",
                        "Varsayılan Şablonlar", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                    {
                        templates = ExcelPivotAutomator.GetDefaultTemplates();
                        ExcelPivotAutomator.SaveTemplates(templates);
                        refreshTemplatesCombo(defaultIsForward ? 3 : 0);
                        lblStatus.Text = "↺ Varsayılan şablonlar yüklendi.";
                    }
                };

                Action scanOpenExcelNow = () =>
                {
                    try
                    {
                        dlg.Cursor = Cursors.WaitCursor;
                        List<ExcelPivotTargetInfo> found = ExcelPivotAutomator.DiscoverOpenExcelTargets();
                        currentTargets = found;
                        cmbExcelTargets.Items.Clear();
                        foreach (ExcelPivotTargetInfo item in currentTargets)
                            cmbExcelTargets.Items.Add(item);

                        if (cmbExcelTargets.Items.Count > 0)
                        {
                            cmbExcelTargets.SelectedIndex = 0;
                            lblStatus.Text = string.Format("🟢 Açık Excel'de {0} Pivot / Tablo hedefi bulundu.", currentTargets.Count);
                        }
                        else
                        {
                            lblStatus.Text = "⚪ Açık Excel bulunamadı. Excel'i açıp '🔍 Açık Excel'i Yenile' veya '📂 Dosyadan Seç' butonuna basabilirsiniz.";
                        }
                    }
                    finally
                    {
                        dlg.Cursor = Cursors.Default;
                    }
                };

                btnScanOpenExcel.Click += (s, e) => scanOpenExcelNow();

                btnPickExcelFile.Click += (s, e) =>
                {
                    using (OpenFileDialog ofd = new OpenFileDialog())
                    {
                        ofd.Title = "Pivot Tablosu Düzenlenecek Excel Dosyasını Seçin";
                        ofd.Filter = "Excel Çalışma Kitapları (*.xlsx;*.xlsm;*.xlsb;*.xls)|*.xlsx;*.xlsm;*.xlsb;*.xls|Tüm Dosyalar (*.*)|*.*";
                        if (ofd.ShowDialog(dlg) != DialogResult.OK)
                            return;

                        try
                        {
                            dlg.Cursor = Cursors.WaitCursor;
                            lblStatus.Text = "⏳ Seçilen dosyadaki Pivot Tablolar taranıyor...";
                            Application.DoEvents();

                            List<ExcelPivotTargetInfo> fileTargets = ExcelPivotAutomator.DiscoverFileTargets(ofd.FileName);
                            if (fileTargets.Count > 0)
                            {
                                currentTargets = fileTargets;
                                cmbExcelTargets.Items.Clear();
                                foreach (ExcelPivotTargetInfo item in currentTargets)
                                    cmbExcelTargets.Items.Add(item);
                                cmbExcelTargets.SelectedIndex = 0;
                                lblStatus.Text = string.Format("📂 '{0}' içinde {1} Pivot / Tablo hedefi bulundu.", Path.GetFileName(ofd.FileName), fileTargets.Count);
                            }
                        }
                        finally
                        {
                            dlg.Cursor = Cursors.Default;
                        }
                    }
                };

                Action<bool> captureFromSelectedTarget = (overwriteEditorBoxes) =>
                {
                    ExcelPivotTargetInfo selTarget = cmbExcelTargets.SelectedItem as ExcelPivotTargetInfo;
                    if (selTarget == null)
                    {
                        MessageBox.Show("Lütfen önce üstteki listeden açık bir Excel Pivot Tablosu veya dosya seçin.", "Hedef Seçilmedi", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    try
                    {
                        dlg.Cursor = Cursors.WaitCursor;
                        string msg;
                        ExcelPivotCapturedLayout cap = ExcelPivotAutomator.CaptureLayoutAndFields(selTarget, out msg);
                        if (cap.AllAvailableFields.Count > 0)
                        {
                            allDiscoveredFields = cap.AllAvailableFields;
                            refreshAvailableFieldList();
                        }

                        if (overwriteEditorBoxes)
                        {
                            if (cap.FilterSpecs.Count > 0 || cap.RowFields.Count > 0 || cap.ValueFields.Count > 0)
                            {
                                txtFilters.Text = string.Join(Environment.NewLine, cap.FilterSpecs.ToArray());
                                txtRows.Text = string.Join(Environment.NewLine, cap.RowFields.ToArray());
                                txtColumns.Text = string.Join(Environment.NewLine, cap.ColumnFields.ToArray());
                                txtValues.Text = string.Join(Environment.NewLine, cap.ValueFields.ToArray());
                                txtTemplateName.Text = string.Format("[{0}] {1} ({2})",
                                    cmbTargetDataset.SelectedIndex == 1 ? "İleri Veri" : "Geçmiş Veri",
                                    selTarget.WorkbookName,
                                    !string.IsNullOrWhiteSpace(selTarget.PivotTableName) ? selTarget.PivotTableName : selTarget.SheetName);
                            }
                        }

                        lblStatus.Text = msg;
                    }
                    finally
                    {
                        dlg.Cursor = Cursors.Default;
                    }
                };

                btnCaptureFromExcel.Click += (s, e) => captureFromSelectedTarget(true);
                btnScanFieldsOnly.Click += (s, e) => captureFromSelectedTarget(false);

                btnOnlyConfigureExcel.Click += (s, e) =>
                {
                    ExcelPivotTargetInfo selTarget = cmbExcelTargets.SelectedItem as ExcelPivotTargetInfo;
                    if (selTarget == null)
                    {
                        MessageBox.Show("Lütfen önce hedef bir Excel Pivot Tablosu seçin.", "Hedef Seçilmedi", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    try
                    {
                        dlg.Cursor = Cursors.WaitCursor;
                        lblStatus.Text = "⏳ Excel'deki Pivot Tablo şablona göre düzenleniyor...";
                        Application.DoEvents();

                        ExcelPivotTemplate tpl = buildCurrentTemplateFromUi();
                        string msg;
                        List<KeyValuePair<int, List<string>>> dummyRows;
                        bool ok = ExcelPivotAutomator.ApplyTemplateToExcelPivot(
                            selTarget,
                            tpl,
                            getActiveAgencyRoutes(),
                            true,
                            out dummyRows,
                            out msg,
                            _wizAgencyRequests);

                        lblStatus.Text = msg;
                        if (!ok)
                            MessageBox.Show(msg, "Pivot Düzenleme", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                    finally
                    {
                        dlg.Cursor = Cursors.Default;
                    }
                };

                btnExecuteAndLoadToWizard.Click += async (s, e) =>
                {
                    ExcelPivotTargetInfo selTarget = cmbExcelTargets.SelectedItem as ExcelPivotTargetInfo;
                    if (selTarget == null)
                    {
                        MessageBox.Show("Lütfen önce üstteki listeden açık bir Excel Pivot Tablosu veya dosya seçin.", "Hedef Seçilmedi", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    bool isForward = cmbTargetDataset.SelectedIndex == 1;
                    bool appendMode = chkAppendMode.Checked;
                    ExcelPivotTemplate tpl = buildCurrentTemplateFromUi();
                    tpl.TargetDataset = isForward ? "FORWARD" : "PAST";

                    try
                    {
                        dlg.Cursor = Cursors.WaitCursor;
                        btnExecuteAndLoadToWizard.Enabled = false;
                        lblStatus.Text = "⏳ Pivot Tablo otomatik düzenleniyor ve veriler Ücret Sihirbazı'na aktarılıyor...";
                        Application.DoEvents();

                        string statusMsg;
                        List<CompanyFlightMetricRow> loaded = ExcelPivotAutomator.ApplyTemplateAndParseMetrics(
                            selTarget,
                            tpl,
                            getActiveAgencyRoutes(),
                            GroupFareWizardEngine.DefaultAircraftSeats,
                            false,
                            out statusMsg,
                            _wizAgencyRequests);

                        lblStatus.Text = statusMsg;

                        if (loaded == null || loaded.Count == 0)
                        {
                            MessageBox.Show(
                                statusMsg + "\n\nLütfen şablondaki Satır (MARKET_SEMIROUTE / Parkur, FLIGHT_YM / Ay, FLIGHT_YMD / Tarih) ve Değer (CAP, CYCLE, PAX, LF, UNIT_REV) alanlarının Pivot Tablonuzdaki alanlarla uyumlu olduğundan emin olun.\n\nİpucu: Excel'de Pivotunuzu 1 kez kurup '📥 Mevcut Düzeni Çek' butonuna basarak kendi alan adlarınızı otomatik kaydedebilirsiniz.",
                                "Veri Ayrıştırılamadı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return;
                        }

                        if (isForward)
                        {
                            if (!appendMode || _wizForwardFlights == null)
                                _wizForwardFlights = loaded;
                            else
                                _wizForwardFlights.AddRange(loaded);

                            List<CompanyFlightMetricRow> snap = new List<CompanyFlightMetricRow>(_wizForwardFlights);
                            await Task.Run(() => GroupFareWizardEngine.SaveCompanyMetricsToCache(GroupFareWizardEngine.ForwardFlightsCacheFilePath, snap));
                        }
                        else
                        {
                            if (!appendMode || _wizPastFlights == null)
                                _wizPastFlights = loaded;
                            else
                                _wizPastFlights.AddRange(loaded);

                            List<CompanyFlightMetricRow> snap = new List<CompanyFlightMetricRow>(_wizPastFlights);
                            await Task.Run(() => GroupFareWizardEngine.SaveCompanyMetricsToCache(GroupFareWizardEngine.PastFlightsCacheFilePath, snap));
                        }

                        RefreshWizardDataStatusLabels();
                        if (_wizAgencyRequests != null && _wizAgencyRequests.Count > 0)
                        {
                            RunWizardAnalysis(false);
                        }

                        MessageBox.Show(
                            statusMsg + string.Format("\n\nHedef Havuz: {0}\nToplam Kayıt: {1:N0} satır.",
                                isForward ? "1B. İleri Tarihli Uçuşlar Raporu" : "1A. Geçmiş Yıllar Gerçekleşmiş Uçuş Raporu",
                                isForward ? _wizForwardFlights.Count : _wizPastFlights.Count),
                            "Pivot Otomasyonu Tamamlandı", MessageBoxButtons.OK, MessageBoxIcon.Information);

                        dlg.DialogResult = DialogResult.OK;
                        dlg.Close();
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Pivot verisi çekilirken hata oluştu:\n" + ex.Message, "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                    finally
                    {
                        if (!dlg.IsDisposed)
                        {
                            btnExecuteAndLoadToWizard.Enabled = true;
                            dlg.Cursor = Cursors.Default;
                        }
                    }
                };

                // Başlangıçta varsayılan şablonu seç ve açık Excel'leri tara
                int defaultTplIdx = 0;
                for (int i = 0; i < templates.Count; i++)
                {
                    bool tplIsFw = string.Equals(templates[i].TargetDataset, "FORWARD", StringComparison.OrdinalIgnoreCase);
                    if (tplIsFw == defaultIsForward)
                    {
                        defaultTplIdx = i;
                        break;
                    }
                }
                refreshTemplatesCombo(defaultTplIdx);

                dlg.Shown += (s, e) =>
                {
                    scanOpenExcelNow();
                    if (cmbExcelTargets.SelectedItem != null)
                    {
                        captureFromSelectedTarget(false);
                    }
                };

                dlg.ShowDialog(this);
            }
        }

        private Panel CreatePivotZoneEditorBox(string title, string subtitle, out TextBox txtBox)
        {
            Panel box = new Panel
            {
                Dock = DockStyle.Fill,
                Margin = new Padding(4),
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                Padding = new Padding(6)
            };

            Label lblTitle = new Label
            {
                Text = title,
                Dock = DockStyle.Top,
                Height = 18,
                Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                ForeColor = BrandNavy
            };

            Label lblSub = new Label
            {
                Text = subtitle,
                Dock = DockStyle.Top,
                Height = 16,
                Font = new Font("Segoe UI", 7.25f, FontStyle.Italic),
                ForeColor = BrandTextMuted
            };

            txtBox = new TextBox
            {
                Multiline = true,
                ScrollBars = ScrollBars.Vertical,
                Dock = DockStyle.Fill,
                Font = new Font("Consolas", 8.75f, FontStyle.Regular),
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = Color.FromArgb(252, 253, 255)
            };

            box.Controls.Add(txtBox);
            box.Controls.Add(lblSub);
            box.Controls.Add(lblTitle);
            return box;
        }

        private static List<string> SplitMultilineText(string raw)
        {
            List<string> list = new List<string>();
            if (string.IsNullOrWhiteSpace(raw)) return list;
            string[] parts = raw.Split(new char[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (string p in parts)
            {
                string t = p.Trim();
                if (!string.IsNullOrWhiteSpace(t))
                    list.Add(t);
            }
            return list;
        }
    }
}
