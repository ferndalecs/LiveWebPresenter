using System;
using System.Drawing;
using System.Windows.Forms;
using LiveWebPresenter.Services;

namespace LiveWebPresenter.UI
{
    /// <summary>
    /// Covers a browser surface while it loads, when it fails, or before it is started. Never
    /// leaves an unexplained blank rectangle: it always says what is happening and what to do.
    /// </summary>
    internal sealed class StatusOverlay : Panel
    {
        public event EventHandler RetryClicked, EditClicked, OpenExternalClicked, ShowPreviewClicked, KeepWaitingClicked, StartClicked;

        private readonly Label _icon = new Label();
        private readonly Label _title = new Label();
        private readonly Label _message = new Label();
        private readonly Spinner _spinner = new Spinner();
        private readonly FlowLayoutPanel _buttons = new FlowLayoutPanel();
        private readonly TableLayoutPanel _stack = new TableLayoutPanel();
        private Image _background;
        private bool _veil = true;

        public StatusOverlay()
        {
            DoubleBuffered = true;
            BackColor = Theme.Surface;
            ForeColor = Theme.Text;
            Dock = DockStyle.Fill;

            _icon.Font = Theme.IconFont(26f);
            _icon.AutoSize = true;
            _icon.ForeColor = Theme.SubtleText;
            _icon.Anchor = AnchorStyles.None;
            _title.Font = Theme.Heading;
            _title.AutoSize = true;
            _title.Anchor = AnchorStyles.None;
            _title.TextAlign = ContentAlignment.MiddleCenter;
            _message.Font = Theme.Body;
            _message.ForeColor = Theme.SubtleText;
            _message.AutoSize = true;
            _message.Anchor = AnchorStyles.None;
            _message.TextAlign = ContentAlignment.MiddleCenter;
            _spinner.Anchor = AnchorStyles.None;
            _spinner.ForeColor = Theme.Text;
            _buttons.AutoSize = true;
            _buttons.WrapContents = true;
            _buttons.Anchor = AnchorStyles.None;
            _buttons.Padding = new Padding(0, 8, 0, 0);

            _stack.ColumnCount = 1;
            _stack.AutoSize = true;
            _stack.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            _stack.BackColor = Color.Transparent;
            _stack.Controls.Add(_spinner);
            _stack.Controls.Add(_icon);
            _stack.Controls.Add(_title);
            _stack.Controls.Add(_message);
            _stack.Controls.Add(_buttons);
            Controls.Add(_stack);
            Resize += (s, e) => Relayout();
        }

        /// <summary>Optional faded image drawn behind the text (e.g. the saved preview).</summary>
        public Image BackgroundPreview
        {
            get => _background;
            set { _background = value; Invalidate(); }
        }

        /// <summary>Only the preview image, at full strength: indistinguishable from the slide.</summary>
        public void ShowPreviewOnly()
        {
            Prepare(false, null, "", null);
            _title.Visible = false;
            _veil = false;
            Invalidate();
        }

        public void ShowNeutral(string text)
        {
            Prepare(false, Theme.GlyphGlobe, text, null);
        }

        public void ShowLoading(string target)
        {
            Prepare(true, null, "Loading " + target + "…", null);
        }

        public void ShowStart(string target)
        {
            Prepare(false, Theme.GlyphPlay, "Live web page: " + target, "Click to load the live page.");
            AddButton("Load live page", StartClicked, true);
        }

        public void ShowError(ErrorInfo info, bool canEdit, bool offerKeepWaiting)
        {
            Prepare(false, Theme.GlyphWarning, info.Title, info.Message);
            if (offerKeepWaiting) AddButton("Keep waiting", KeepWaitingClicked, false);
            if ((info.Actions & RecoveryAction.Retry) != 0) AddButton("Retry", RetryClicked, true);
            if (canEdit && (info.Actions & RecoveryAction.EditAddress) != 0) AddButton("Edit address", EditClicked, false);
            if ((info.Actions & RecoveryAction.OpenExternal) != 0) AddButton("Open in browser", OpenExternalClicked, false);
            if ((info.Actions & RecoveryAction.ShowPreview) != 0) AddButton("Show saved preview", ShowPreviewClicked, false);
        }

        private void Prepare(bool spinning, string glyph, string title, string message)
        {
            SuspendLayout();
            _veil = true;
            _title.Visible = true;
            _spinner.Visible = spinning;
            _icon.Visible = glyph != null;
            _icon.Text = glyph ?? "";
            _title.Text = title ?? "";
            _message.Visible = !string.IsNullOrEmpty(message);
            _message.Text = message ?? "";
            foreach (Control c in _buttons.Controls) c.Dispose();
            _buttons.Controls.Clear();
            _buttons.Visible = false;
            AccessibleName = title;
            ResumeLayout(true);
            Relayout();
            Invalidate();
        }

        private void AddButton(string text, EventHandler handler, bool primary)
        {
            var b = new Button { Text = text, AutoSize = true, Padding = new Padding(10, 2, 10, 2), Margin = new Padding(4), MinimumSize = new Size(0, 30) };
            if (primary) Theme.StylePrimary(b); else Theme.StyleSecondary(b);
            b.Click += (s, e) => handler?.Invoke(this, EventArgs.Empty);
            _buttons.Controls.Add(b);
            _buttons.Visible = true;
            Relayout();
        }

        private void Relayout()
        {
            int maxWidth = Math.Max(120, Width - 40);
            _message.MaximumSize = new Size(Math.Min(maxWidth, 520), 0);
            _title.MaximumSize = new Size(Math.Min(maxWidth, 560), 0);
            _buttons.MaximumSize = new Size(maxWidth, 0);
            var pref = _stack.GetPreferredSize(new Size(maxWidth, 0));
            _stack.Size = pref;
            _stack.Location = new Point(Math.Max(0, (Width - pref.Width) / 2), Math.Max(0, (Height - pref.Height) / 2));
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            base.OnPaintBackground(e);
            if (_background == null) return;
            e.Graphics.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
            e.Graphics.DrawImage(_background, ClientRectangle);
            if (_veil)
                using (var veil = new SolidBrush(Color.FromArgb(238, BackColor))) e.Graphics.FillRectangle(veil, ClientRectangle); // a hint of the preview, text stays legible
        }
    }
}
