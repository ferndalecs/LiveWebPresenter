using System;
using System.Drawing;
using System.Windows.Forms;

namespace LiveWebPresenter.UI
{
    /// <summary>Optional compact browser controls (Back, Forward, Reload, Home, Open in browser).</summary>
    internal sealed class NavigationBar : Panel
    {
        public event EventHandler BackClicked, ForwardClicked, ReloadClicked, HomeClicked, ExternalClicked;
        private readonly Button _back, _forward, _reload, _home, _external;
        private readonly Label _address = new Label();
        private readonly ToolTip _tips = new ToolTip();

        public NavigationBar()
        {
            Dock = DockStyle.Top;
            Height = 32;
            BackColor = Theme.Surface;
            ForeColor = Theme.Text;
            Padding = new Padding(4, 2, 4, 2);
            _back = Make(Theme.GlyphBack, "Back", (s, e) => BackClicked?.Invoke(this, e));
            _forward = Make(Theme.GlyphForward, "Forward", (s, e) => ForwardClicked?.Invoke(this, e));
            _reload = Make(Theme.GlyphRefresh, "Reload", (s, e) => ReloadClicked?.Invoke(this, e));
            _home = Make(Theme.GlyphHome, "Start page", (s, e) => HomeClicked?.Invoke(this, e));
            _external = Make(Theme.GlyphOpenExternal, "Open in your web browser", (s, e) => ExternalClicked?.Invoke(this, e));
            _external.Dock = DockStyle.Right;
            _address.Dock = DockStyle.Fill;
            _address.TextAlign = ContentAlignment.MiddleLeft;
            _address.AutoEllipsis = true;
            _address.ForeColor = Theme.SubtleText;
            _address.Padding = new Padding(6, 0, 0, 0);
            Controls.Add(_address);
            Controls.Add(_external);
            Controls.Add(_home);
            Controls.Add(_reload);
            Controls.Add(_forward);
            Controls.Add(_back);
        }

        private Button Make(string glyph, string tip, EventHandler click)
        {
            var b = new Button
            {
                Text = glyph, Font = Theme.IconFont(10f), Width = 32, Dock = DockStyle.Left, FlatStyle = FlatStyle.Flat,
                BackColor = Theme.Surface, ForeColor = Theme.Text, TabStop = false, AccessibleName = tip, Cursor = Cursors.Hand,
            };
            b.FlatAppearance.BorderSize = 0;
            b.Click += click;
            _tips.SetToolTip(b, tip);
            return b;
        }

        public void Update(bool canBack, bool canForward, string address)
        {
            _back.Enabled = canBack;
            _forward.Enabled = canForward;
            _address.Text = address ?? "";
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) _tips.Dispose();
            base.Dispose(disposing);
        }
    }
}
