using System;
using System.Drawing;
using System.Windows.Forms;
using Microsoft.Win32;

namespace LiveWebPresenter.UI
{
    /// <summary>Office-style colours and fonts. Follows the Windows light/dark app setting.</summary>
    internal static class Theme
    {
        public static bool IsDark
        {
            get
            {
                try
                {
                    using (var k = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"))
                        return k != null && k.GetValue("AppsUseLightTheme") is int v && v == 0;
                }
                catch { return false; }
            }
        }

        public static bool HighContrast => SystemInformation.HighContrast;

        // PowerPoint's accent (the ribbon tab colour) and neutrals.
        public static readonly Color Accent = Color.FromArgb(0xC4, 0x3E, 0x1C);
        public static readonly Color AccentHover = Color.FromArgb(0xA9, 0x35, 0x18);
        public static Color Window => HighContrast ? SystemColors.Window : IsDark ? Color.FromArgb(0x29, 0x29, 0x29) : Color.White;
        public static Color Surface => HighContrast ? SystemColors.Control : IsDark ? Color.FromArgb(0x20, 0x20, 0x20) : Color.FromArgb(0xF3, 0xF3, 0xF3);
        public static Color Text => HighContrast ? SystemColors.WindowText : IsDark ? Color.FromArgb(0xF2, 0xF2, 0xF2) : Color.FromArgb(0x24, 0x24, 0x24);
        public static Color SubtleText => HighContrast ? SystemColors.GrayText : IsDark ? Color.FromArgb(0xC8, 0xC8, 0xC8) : Color.FromArgb(0x5C, 0x5C, 0x5C);
        public static Color Border => HighContrast ? SystemColors.WindowFrame : IsDark ? Color.FromArgb(0x4A, 0x4A, 0x4A) : Color.FromArgb(0xD1, 0xD1, 0xD1);
        public static Color Warning => IsDark ? Color.FromArgb(0xFC, 0xE1, 0x00) : Color.FromArgb(0x8A, 0x5A, 0x00);
        public static Color WarningBack => IsDark ? Color.FromArgb(0x43, 0x35, 0x19) : Color.FromArgb(0xFF, 0xF4, 0xCE);
        public static Color ErrorText => IsDark ? Color.FromArgb(0xFF, 0x99, 0xA4) : Color.FromArgb(0xA4, 0x26, 0x2C);

        public static Font Body => new Font("Segoe UI", 9f);
        public static Font BodyLarge => new Font("Segoe UI", 10.5f);
        public static Font Title => new Font("Segoe UI Semibold", 13f);
        public static Font Heading => new Font("Segoe UI Semibold", 10.5f);
        public static Font Small => new Font("Segoe UI", 8.25f);

        /// <summary>Segoe Fluent Icons (Windows 11) or Segoe MDL2 Assets (Windows 10).</summary>
        public static Font IconFont(float size)
        {
            using (var probe = new Font("Segoe Fluent Icons", size))
                if (probe.Name == "Segoe Fluent Icons") return new Font("Segoe Fluent Icons", size);
            return new Font("Segoe MDL2 Assets", size);
        }

        public const string GlyphBack = "", GlyphForward = "", GlyphRefresh = "", GlyphHome = "",
            GlyphOpenExternal = "", GlyphVolume = "", GlyphMute = "", GlyphWarning = "",
            GlyphGlobe = "", GlyphError = "", GlyphPlay = "", GlyphLock = "", GlyphInfo = "";

        public static void StylePrimary(Button b)
        {
            b.FlatStyle = FlatStyle.Flat;
            b.BackColor = Accent;
            b.ForeColor = Color.White;
            b.FlatAppearance.BorderColor = Accent;
            b.FlatAppearance.MouseOverBackColor = AccentHover;
            b.Font = new Font("Segoe UI Semibold", 9f);
            b.Cursor = Cursors.Hand;
            b.UseVisualStyleBackColor = false;
        }

        public static void StyleSecondary(Button b)
        {
            b.FlatStyle = FlatStyle.Flat;
            b.BackColor = Window;
            b.ForeColor = Text;
            b.FlatAppearance.BorderColor = Border;
            b.FlatAppearance.MouseOverBackColor = Surface;
            b.Font = Body;
            b.Cursor = Cursors.Hand;
            b.UseVisualStyleBackColor = false;
        }

        public static void Apply(Form f)
        {
            f.Font = Body;
            f.BackColor = Window;
            f.ForeColor = Text;
            f.AutoScaleMode = AutoScaleMode.Font;
            try
            {
                var icon = typeof(Theme).Assembly.GetManifestResourceStream("LiveWebPresenter.AppIcon.ico");
                if (icon != null) f.Icon = new Icon(icon);
            }
            catch { }
            if (IsDark) TryDarkTitleBar(f);
        }

        [System.Runtime.InteropServices.DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int value, int size);

        private static void TryDarkTitleBar(Form f)
        {
            f.HandleCreated += (s, e) =>
            {
                try { int on = 1; DwmSetWindowAttribute(f.Handle, 20, ref on, 4); } catch { }
            };
        }
    }
}
