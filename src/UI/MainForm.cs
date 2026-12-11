using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace FareWizard
{
    public partial class MainForm : Form
    {
        // Kurumsal Renk Paleti
        private static readonly Color BrandNavy = Color.FromArgb(0, 36, 85);           // #002455 - Koyu Lacivert
        private static readonly Color BrandSky = Color.FromArgb(0, 140, 255);          // #008CFF - Canlı Mavi
        private static readonly Color BrandIce = Color.FromArgb(238, 241, 242);        // #EEF1F2 - Açık Buz Grisi Zemin
        private static readonly Color BrandIceBorder = Color.FromArgb(210, 222, 238);  // #D2DEEE - Kart Çerçevesi
        private static readonly Color BrandNavyDark = Color.FromArgb(0, 22, 54);       // #001636 - Gece Laciverti
        private static readonly Color BrandTextMuted = Color.FromArgb(85, 105, 128);   // İkincil Etiket Rengi

        // Koyu Tema (Dark Mode) Renk Paleti
        private static readonly Color DarkBgMain = Color.FromArgb(11, 24, 43);         // #0B182B
        private static readonly Color DarkBgCard = Color.FromArgb(18, 37, 66);         // #122542
        private static readonly Color DarkBorder = Color.FromArgb(38, 68, 110);        // #26446E
        private static readonly Color DarkTextPrimary = Color.FromArgb(232, 240, 250); // #E8F0FA
        private static readonly Color DarkTextMuted = Color.FromArgb(150, 175, 205);   // #96AFCD

        // Satır Durum Renkleri
        private static readonly Color RowSuccessBack = Color.FromArgb(212, 245, 223);
        private static readonly Color RowSuccessFore = Color.FromArgb(14, 98, 45);
        private static readonly Color RowSkippedBack = Color.FromArgb(255, 243, 205);
        private static readonly Color RowSkippedFore = Color.FromArgb(138, 88, 0);
        private static readonly Color RowErrorBack = Color.FromArgb(255, 220, 225);
        private static readonly Color RowErrorFore = Color.FromArgb(150, 18, 30);

        private AppConfig _config;
        private ToolTip _toolTip;
        private Button _btnToggleTheme;
        private Panel _pagesHost;

        public MainForm()
        {
            _config = AppConfig.Load();
            LoadEmbeddedIcon();
            InitializeGui();
        }

        private void LoadEmbeddedIcon()
        {
            try
            {
                Icon appIco = BrandRenderer.GetAppIcon();
                if (appIco != null)
                {
                    this.Icon = appIco;
                }
            }
            catch { }
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            BrandRenderer.HideConsoleAndBringToFront(this);
            RefreshWizardDataStatusLabels();
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            try
            {
                if (_config != null)
                {
                    _config.Save();
                }
            }
            catch { }
            base.OnFormClosing(e);
        }

        private void InitializeGui()
        {
            this.Text = "Fare Wizard — Grup Ücreti Çalışma Sihirbazı";
            this.ShowInTaskbar = true;
            this.Size = new Size(1280, 840);
            this.MinimumSize = new Size(1100, 760);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.BackColor = BrandIce;
            this.Font = new Font("Segoe UI", 9f, FontStyle.Regular);
            this.DoubleBuffered = true;
            this.KeyPreview = true;
            this.AllowDrop = true;

            // Sürükle-Bırak (Drag & Drop) Desteği (Pencerenin her yerinde çalışır)
            this.DragEnter += MainForm_DragEnter;
            this.DragDrop += MainForm_DragDrop;

            // Klavye Kısayolu: Ctrl+V ile panodan acente grup taleplerini yapıştır
            this.KeyDown += (s, e) =>
            {
                if (e.Control && e.KeyCode == Keys.V)
                {
                    Control focused = this.ActiveControl;
                    if (!(focused is TextBox) && !(focused is NumericUpDown) && !(focused is ComboBox) && !(focused is RichTextBox))
                    {
                        PasteWizardAgencyRequestsFromClipboard();
                        e.Handled = true;
                    }
                }
            };

            _toolTip = new ToolTip { InitialDelay = 250, AutoPopDelay = 10000 };

            // =================================================================
            // 1. ÜST KURUMSAL BAŞLIK BARI (Logo + Fare Wizard Başlık + Tema)
            // =================================================================
            Panel headerPanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = 68,
                BackColor = BrandNavy
            };
            headerPanel.Paint += (s, e) =>
            {
                using (SolidBrush skyBrush = new SolidBrush(BrandSky))
                {
                    e.Graphics.FillRectangle(skyBrush, 0, headerPanel.Height - 3, headerPanel.Width, 3);
                }
            };

            Panel logoBadge = new Panel
            {
                Location = new Point(14, 7),
                Size = new Size(140, 52),
                BackColor = BrandNavy
            };
            logoBadge.Paint += (s, e) =>
            {
                Rectangle r = new Rectangle(0, 0, logoBadge.Width, logoBadge.Height);
                BrandRenderer.DrawUploadedAjetLogo(e.Graphics, r);
            };
            headerPanel.Controls.Add(logoBadge);

            Label lblTitle = new Label
            {
                Text = "Fare Wizard",
                UseMnemonic = false,
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 14f, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(168, 9)
            };
            Label lblSub = new Label
            {
                Text = "Grup Ücreti Çalışma Sihirbazı  •  Yield & Kapasite  •  Vergi (USD)  •  Peak & Mil  •  Excel Pivot",
                UseMnemonic = false,
                ForeColor = BrandIce,
                Font = new Font("Segoe UI", 8.5f, FontStyle.Regular),
                AutoSize = true,
                Location = new Point(170, 38)
            };
            headerPanel.Controls.Add(lblTitle);
            headerPanel.Controls.Add(lblSub);

            Label lblShortcutHint = new Label
            {
                Text = "💡 Excel sürükle-bırak veya Ctrl+V ile talep yapıştır",
                UseMnemonic = false,
                ForeColor = Color.FromArgb(195, 224, 250),
                Font = new Font("Segoe UI", 8f, FontStyle.Italic),
                AutoSize = true
            };

            _btnToggleTheme = new Button
            {
                Text = _config.DarkMode ? "☀ Açık Tema" : "🌙 Koyu Tema",
                UseMnemonic = false,
                Size = new Size(112, 28),
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.FromArgb(0, 52, 112),
                ForeColor = BrandIce,
                Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            _btnToggleTheme.FlatAppearance.BorderColor = BrandSky;
            _btnToggleTheme.FlatAppearance.BorderSize = 1;
            _btnToggleTheme.Click += (s, e) =>
            {
                _config.DarkMode = !_config.DarkMode;
                _btnToggleTheme.Text = _config.DarkMode ? "☀ Açık Tema" : "🌙 Koyu Tema";
                _config.Save();
                ApplyTheme();
            };
            _toolTip.SetToolTip(_btnToggleTheme, "Fare Wizard Açık (Buz Grisi) ve Koyu (Gece Laciverti) çalışma teması arasında geçiş yapar.");

            Action layoutHeaderRightControls = () =>
            {
                int rightEdge = headerPanel.ClientSize.Width - 14;
                _btnToggleTheme.Location = new Point(rightEdge - _btnToggleTheme.Width, 19);
                lblShortcutHint.Location = new Point(_btnToggleTheme.Left - lblShortcutHint.Width - 14, 25);
                lblShortcutHint.Visible = (lblShortcutHint.Left > lblSub.Right + 16);
            };
            headerPanel.Resize += (s, e) => layoutHeaderRightControls();
            headerPanel.Controls.Add(lblShortcutHint);
            headerPanel.Controls.Add(_btnToggleTheme);
            layoutHeaderRightControls();

            // =================================================================
            // 2. ANA İÇERİK KONTEYNERİ (DOĞRUDAN FARE WIZARD MODÜLÜ)
            // =================================================================
            _pagesHost = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = BrandIce
            };

            _pageFareWizard = BuildFareWizardTabPage();
            _pageFareWizard.Visible = true;
            _pagesHost.Controls.Add(_pageFareWizard);

            this.Controls.Add(_pagesHost);
            this.Controls.Add(headerPanel);

            if (_config.DarkMode)
            {
                ApplyTheme();
            }
        }

        // =====================================================================
        // SÜRÜKLE-BIRAK (DRAG & DROP) DESTEĞİ
        // =====================================================================
        private void MainForm_DragEnter(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                if (files != null && files.Length > 0)
                {
                    string ext = (Path.GetExtension(files[0]) ?? "").ToLowerInvariant();
                    if (ext == ".xlsx" || ext == ".csv" || ext == ".txt")
                    {
                        e.Effect = DragDropEffects.Copy;
                        return;
                    }
                }
            }
            e.Effect = DragDropEffects.None;
        }

        private void MainForm_DragDrop(object sender, DragEventArgs e)
        {
            try
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                    if (files != null && files.Length > 0 && File.Exists(files[0]))
                    {
                        LoadWizardAgencyRequestsFromFile(files[0]);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Sürükle-bırak işlemi sırasında hata:\n" + ex.Message, "Sürükle-Bırak Hatası", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
