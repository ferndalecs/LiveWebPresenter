using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using LiveWebPresenter.Security;

namespace LiveWebPresenter.UI
{
    internal enum TrustDecision { AllowAlways, AllowOnce, Deny }

    /// <summary>Asked before live content from unfamiliar sources loads (e.g. a presentation someone sent you).</summary>
    internal sealed class TrustDialog : Form
    {
        public TrustDecision Decision { get; private set; } = TrustDecision.Deny;

        private TrustDialog(IList<string> keys)
        {
            Theme.Apply(this);
            Text = "LiveWeb Presenter — Allow live web content?";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            TopMost = true; // must appear above a full-screen slide show
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;

            var root = new TableLayoutPanel { AutoSize = true, ColumnCount = 2, Padding = new Padding(20, 18, 20, 16), MaximumSize = new Size(620, 0) };
            var icon = new Label { Text = Theme.GlyphLock, Font = Theme.IconFont(22f), ForeColor = Theme.Accent, AutoSize = true, Margin = new Padding(0, 2, 14, 0) };
            var title = new Label { Text = "This presentation shows live content from the web", Font = Theme.Heading, AutoSize = true, MaximumSize = new Size(520, 0) };
            var body = new Label
            {
                AutoSize = true, MaximumSize = new Size(520, 0), Margin = new Padding(3, 8, 3, 6),
                Text = "Live pages run the website's own code inside PowerPoint, like opening the site in a browser. Only allow sources you trust. If you choose Don't load, the slides show their saved preview pictures instead.",
            };
            var list = new Label
            {
                AutoSize = true, MaximumSize = new Size(520, 0), Margin = new Padding(3, 4, 3, 10), Font = Theme.Body,
                Text = string.Join(Environment.NewLine, keys.Take(8).Select(k => "•  " + TrustStore.Describe(k))) + (keys.Count > 8 ? Environment.NewLine + "•  …and " + (keys.Count - 8) + " more" : ""),
            };
            var buttons = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Dock = DockStyle.Fill, Margin = new Padding(0, 6, 0, 0) };
            var deny = MakeButton("&Don't load", TrustDecision.Deny, false);
            var once = MakeButton("Allow this &time", TrustDecision.AllowOnce, false);
            var always = MakeButton("&Allow and remember", TrustDecision.AllowAlways, true);
            buttons.Controls.Add(deny);
            buttons.Controls.Add(once);
            buttons.Controls.Add(always);

            root.Controls.Add(icon, 0, 0);
            root.SetRowSpan(icon, 3);
            root.Controls.Add(title, 1, 0);
            root.Controls.Add(body, 1, 1);
            root.Controls.Add(list, 1, 2);
            root.Controls.Add(buttons, 0, 3);
            root.SetColumnSpan(buttons, 2);
            Controls.Add(root);
            AcceptButton = once;
            CancelButton = deny;
        }

        private Button MakeButton(string text, TrustDecision d, bool primary)
        {
            var b = new Button { Text = text, AutoSize = true, MinimumSize = new Size(110, 32), Margin = new Padding(6, 0, 0, 0), Padding = new Padding(8, 0, 8, 0) };
            if (primary) Theme.StylePrimary(b); else Theme.StyleSecondary(b);
            b.Click += (s, e) => { Decision = d; DialogResult = DialogResult.OK; Close(); };
            return b;
        }

        public static TrustDecision Ask(IWin32Window owner, IList<string> keys)
        {
            using (var dlg = new TrustDialog(keys))
            {
                dlg.ShowDialog(owner);
                return dlg.Decision;
            }
        }
    }
}
