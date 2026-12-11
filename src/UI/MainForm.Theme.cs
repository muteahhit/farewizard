using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace FareWizard
{
    public partial class MainForm : Form
    {
        private static Panel CreateRuleFooter(string text)
        {
            Panel ruleFooter = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 26,
                BackColor = BrandIce
            };
            ruleFooter.Paint += (s, e) =>
            {
                using (Pen p = new Pen(BrandIceBorder, 1f))
                {
                    e.Graphics.DrawLine(p, 0, 0, ruleFooter.Width, 0);
                }
            };
            Label lblRuleFooter = new Label
            {
                Text = text,
                UseMnemonic = false,
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleCenter,
                Font = new Font("Segoe UI", 7.75f, FontStyle.Bold),
                ForeColor = BrandTextMuted
            };
            ruleFooter.Controls.Add(lblRuleFooter);
            return ruleFooter;
        }

        private static Panel CreateStyledCard(DockStyle dock, int height)
        {
            Panel card = new Panel
            {
                Dock = dock,
                Height = height,
                BackColor = Color.White
            };
            card.Paint += (s, e) =>
            {
                using (Pen p = new Pen(BrandIceBorder, 1f))
                {
                    e.Graphics.DrawRectangle(p, 0, 0, card.Width - 1, card.Height - 1);
                }
            };
            return card;
        }

        private static Panel CreateKpiCard(Padding margin, out Panel accentBar, Color accentColor)
        {
            Panel card = new Panel
            {
                Dock = DockStyle.Fill,
                Margin = margin,
                BackColor = Color.White
            };
            card.Paint += (s, e) =>
            {
                using (Pen p = new Pen(BrandIceBorder, 1f))
                {
                    e.Graphics.DrawRectangle(p, 0, 0, card.Width - 1, card.Height - 1);
                }
            };
            accentBar = new Panel
            {
                Dock = DockStyle.Left,
                Width = 4,
                BackColor = accentColor
            };
            card.Controls.Add(accentBar);
            return card;
        }

        private static void AddCardHeader(Panel card, string title, bool darkNavyHeader)
        {
            AddCardHeaderWithAction(card, title, darkNavyHeader, null, null);
        }

        private static void AddCardHeaderWithAction(Panel card, string title, bool darkNavyHeader, string actionText, EventHandler onAction)
        {
            if (string.IsNullOrEmpty(actionText) || onAction == null)
            {
                AddCardHeaderWithMultiActions(card, title, darkNavyHeader, null);
            }
            else
            {
                AddCardHeaderWithMultiActions(card, title, darkNavyHeader, new KeyValuePair<string, EventHandler>[]
                {
                    new KeyValuePair<string, EventHandler>(actionText, onAction)
                });
            }
        }

        private static void AddCardHeaderWithMultiActions(Panel card, string title, bool darkNavyHeader, KeyValuePair<string, EventHandler>[] actions)
        {
            Panel header = new Panel
            {
                Location = new Point(1, 1),
                Size = new Size(card.Width - 2, 30),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                BackColor = darkNavyHeader ? BrandNavy : BrandIce,
                Tag = darkNavyHeader ? "DarkHeader" : "LightHeader"
            };
            header.Paint += (s, e) =>
            {
                using (SolidBrush accent = new SolidBrush(BrandSky))
                {
                    e.Graphics.FillRectangle(accent, 0, 0, 4, header.Height);
                }
                using (Pen bottomLine = new Pen(BrandIceBorder, 1f))
                {
                    e.Graphics.DrawLine(bottomLine, 0, header.Height - 1, header.Width, header.Height - 1);
                }
            };

            Label lbl = new Label
            {
                Text = title,
                UseMnemonic = false,
                Location = new Point(12, 7),
                AutoSize = true,
                Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                ForeColor = darkNavyHeader ? Color.White : BrandNavy
            };
            header.Controls.Add(lbl);

            if (actions != null && actions.Length > 0)
            {
                List<Button> actionBtns = new List<Button>();
                for (int i = 0; i < actions.Length; i++)
                {
                    string actText = actions[i].Key;
                    EventHandler actHandler = actions[i].Value;
                    int btnW = actText.Length > 18 ? 142 : (actText.Length > 12 ? 128 : 78);
                    bool isExcelBtn = actText.Contains("Excel");
                    bool isRetryBtn = actText.Contains("Tekrarla");

                    Button btnAct = new Button
                    {
                        Text = actText,
                        UseMnemonic = false,
                        Size = new Size(btnW, 22),
                        FlatStyle = FlatStyle.Flat,
                        BackColor = darkNavyHeader
                            ? Color.FromArgb(0, 56, 118)
                            : (isExcelBtn ? Color.FromArgb(212, 245, 223) : (isRetryBtn ? Color.FromArgb(255, 243, 205) : Color.White)),
                        ForeColor = darkNavyHeader
                            ? BrandIce
                            : (isExcelBtn ? Color.FromArgb(14, 98, 45) : (isRetryBtn ? Color.FromArgb(138, 88, 0) : BrandNavy)),
                        Font = new Font("Segoe UI", 7.5f, FontStyle.Bold),
                        Cursor = Cursors.Hand
                    };
                    btnAct.FlatAppearance.BorderColor = darkNavyHeader ? BrandSky : BrandIceBorder;
                    btnAct.FlatAppearance.BorderSize = 1;
                    btnAct.Click += actHandler;
                    actionBtns.Add(btnAct);
                    header.Controls.Add(btnAct);
                }

                Action layoutButtons = () =>
                {
                    int rightX = header.ClientSize.Width - 6;
                    for (int i = actionBtns.Count - 1; i >= 0; i--)
                    {
                        Button b = actionBtns[i];
                        b.Location = new Point(rightX - b.Width, 4);
                        rightX = b.Left - 5;
                    }
                };
                header.Resize += (s, e) => layoutButtons();
                layoutButtons();
            }

            card.Controls.Add(header);
        }

        private static Button CreateUtilityButton(string text, int x, int y, int width)
        {
            Button btn = new Button
            {
                Text = text,
                UseMnemonic = false,
                Location = new Point(x, y),
                Size = new Size(width, 32),
                BackColor = Color.White,
                ForeColor = BrandNavy,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btn.FlatAppearance.BorderColor = BrandIceBorder;
            btn.FlatAppearance.BorderSize = 1;
            btn.FlatAppearance.MouseOverBackColor = BrandIce;
            return btn;
        }

        // =====================================================================
        // KOYU TEMA (DARK MODE) & AÇIK TEMA DİNAMİK GEÇİŞ SİSTEMİ
        // =====================================================================
        private void ApplyTheme()
        {
            bool dark = _config.DarkMode;
            Color bgMain = dark ? DarkBgMain : BrandIce;
            Color bgCard = dark ? DarkBgCard : Color.White;
            Color fgPrimary = dark ? DarkTextPrimary : BrandNavy;
            Color fgMuted = dark ? DarkTextMuted : BrandTextMuted;

            this.BackColor = bgMain;
            if (_pagesHost != null) _pagesHost.BackColor = bgMain;

            if (_pageFareWizard != null)
            {
                _pageFareWizard.BackColor = bgMain;
                ApplyThemeRecursive(_pageFareWizard, dark, bgMain, bgCard, fgPrimary, fgMuted);
            }

            SwitchWizardSubTab(_wizardSubTabIndex);
            this.Invalidate(true);
        }

        private void ApplyThemeRecursive(Control parent, bool dark, Color bgMain, Color bgCard, Color fgPrimary, Color fgMuted)
        {
            foreach (Control c in parent.Controls)
            {
                if (c is RichTextBox)
                {
                    continue; // Detay yorum konsolu her zaman gece laciverti kalır
                }
                else if (c is ListView)
                {
                    c.BackColor = dark ? Color.FromArgb(15, 31, 56) : Color.White;
                    c.ForeColor = fgPrimary;
                    c.Invalidate();
                }
                else if (c is TextBox || c is ComboBox || c is NumericUpDown)
                {
                    c.BackColor = dark ? Color.FromArgb(24, 48, 84) : Color.White;
                    c.ForeColor = dark ? Color.White : BrandNavy;
                }
                else if (c is CheckBox)
                {
                    c.ForeColor = fgPrimary;
                }
                else if (c is Label)
                {
                    if (c.ForeColor == BrandNavy || c.ForeColor == DarkTextPrimary)
                        c.ForeColor = fgPrimary;
                    else if (c.ForeColor == BrandTextMuted || c.ForeColor == DarkTextMuted)
                        c.ForeColor = fgMuted;
                }
                else if (c is Panel || c is SplitContainer || c is TableLayoutPanel)
                {
                    string tagStr = c.Tag as string;
                    if (tagStr == "DarkHeader")
                    {
                        c.BackColor = BrandNavy;
                    }
                    else if (tagStr == "LightHeader")
                    {
                        c.BackColor = dark ? Color.FromArgb(24, 48, 84) : BrandIce;
                        foreach (Control hc in c.Controls)
                        {
                            if (hc is Label) hc.ForeColor = fgPrimary;
                        }
                    }
                    else if (tagStr == "SubTabBar")
                    {
                        c.BackColor = dark ? Color.FromArgb(14, 30, 54) : Color.FromArgb(230, 238, 248);
                    }
                    else if (c.Width > 4) // Sol 4px vurgu çubuklarına dokunma
                    {
                        if (c.BackColor == Color.White || c.BackColor == DarkBgCard)
                            c.BackColor = bgCard;
                        else if (c.BackColor == BrandIce || c.BackColor == DarkBgMain || c.BackColor == Color.FromArgb(245, 248, 252) || c.BackColor == Color.FromArgb(236, 244, 253) || c.BackColor == Color.FromArgb(16, 33, 58))
                            c.BackColor = (c.Height == 32 || c.Height == 36) ? (dark ? Color.FromArgb(16, 33, 58) : (c.Height == 36 ? Color.FromArgb(236, 244, 253) : Color.FromArgb(245, 248, 252))) : bgMain;
                    }
                }

                if (c.HasChildren)
                {
                    ApplyThemeRecursive(c, dark, bgMain, bgCard, fgPrimary, fgMuted);
                }
            }
        }
    }
}
