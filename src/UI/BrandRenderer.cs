using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace FareWizard
{
    /// <summary>
    /// Kurumsal logo, pencere ikonu ve konsol gizleme yardımcısı.
    /// </summary>
    public static class BrandRenderer
    {
        [DllImport("kernel32.dll")]
        private static extern IntPtr GetConsoleWindow();

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        public static void HideConsoleAndBringToFront(Form form)
        {
            try
            {
                IntPtr consoleWnd = GetConsoleWindow();
                if (consoleWnd != IntPtr.Zero && (form == null || consoleWnd != form.Handle))
                {
                    ShowWindow(consoleWnd, 0); // SW_HIDE
                }
            }
            catch { }

            if (form != null && !form.IsDisposed)
            {
                try
                {
                    form.ShowInTaskbar = true;
                    form.WindowState = FormWindowState.Normal;
                    form.TopMost = true;
                    form.Activate();
                    form.BringToFront();
                    SetForegroundWindow(form.Handle);
                    form.TopMost = false;
                }
                catch { }
            }
        }

        public static readonly Color BrandNavy = Color.FromArgb(0, 36, 85);
        public static readonly Color BrandSky = Color.FromArgb(0, 140, 255);
        public static readonly Color BrandIce = Color.FromArgb(238, 241, 242);
        public static readonly Color BrandIceBorder = Color.FromArgb(210, 222, 238);

        public const string UploadedAjetLogoBase64 = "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";
        public const string UploadedAjetIconBase64 = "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";

        private static Bitmap _cachedUploadedLogo;
        private static Icon _cachedAppIcon;

        public static Bitmap GetUploadedAjetLogoBitmap()
        {
            if (_cachedUploadedLogo != null) return _cachedUploadedLogo;
            try
            {
                byte[] bytes = Convert.FromBase64String(UploadedAjetLogoBase64);
                using (MemoryStream ms = new MemoryStream(bytes))
                using (Bitmap tmp = new Bitmap(ms))
                {
                    _cachedUploadedLogo = new Bitmap(tmp);
                }
            }
            catch { }
            return _cachedUploadedLogo;
        }

        public static void DrawUploadedAjetLogo(Graphics g, Rectangle targetRect)
        {
            if (g == null || targetRect.Width <= 0 || targetRect.Height <= 0) return;
            Bitmap bmp = GetUploadedAjetLogoBitmap();
            if (bmp == null) return;

            SmoothingMode oldSmooth = g.SmoothingMode;
            InterpolationMode oldInterp = g.InterpolationMode;
            PixelOffsetMode oldPixel = g.PixelOffsetMode;

            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            try
            {
                float ratio = Math.Min((float)targetRect.Width / bmp.Width, (float)targetRect.Height / bmp.Height);
                int drawW = Math.Max(1, (int)Math.Round(bmp.Width * ratio));
                int drawH = Math.Max(1, (int)Math.Round(bmp.Height * ratio));
                int drawX = targetRect.X + (targetRect.Width - drawW) / 2;
                int drawY = targetRect.Y + (targetRect.Height - drawH) / 2;
                g.DrawImage(bmp, new Rectangle(drawX, drawY, drawW, drawH));
            }
            finally
            {
                g.SmoothingMode = oldSmooth;
                g.InterpolationMode = oldInterp;
                g.PixelOffsetMode = oldPixel;
            }
        }

        public static Icon GetAppIcon()
        {
            if (_cachedAppIcon != null) return _cachedAppIcon;
            try
            {
                string icoPath = Path.Combine(AppConfig.AppBaseDir, "farewizard.ico");
                if (File.Exists(icoPath))
                {
                    _cachedAppIcon = new Icon(icoPath);
                    return _cachedAppIcon;
                }
            }
            catch { }
            try
            {
                byte[] bytes = Convert.FromBase64String(UploadedAjetIconBase64);
                using (MemoryStream ms = new MemoryStream(bytes))
                using (Bitmap icoBmp = new Bitmap(ms))
                {
                    _cachedAppIcon = Icon.FromHandle(icoBmp.GetHicon());
                }
            }
            catch { }
            return _cachedAppIcon;
        }
    }
}
