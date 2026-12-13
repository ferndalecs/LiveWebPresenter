using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace LiveWebPresenter.UI
{
    internal enum SlideAction { Previous, Next, End }

    /// <summary>
    /// The small slide show control bar shown over a live page: Previous, slide number, Next, End show.
    /// Custom drawn at the window's own DPI (sizes are given in device pixels), so it stays crisp and
    /// correctly sized on monitors with different scaling.
    /// </summary>
    internal sealed class SlideControlBar : Control
    {
        public event EventHandler<SlideAction> ActionRequested;

        private readonly ToolTip _tips = new ToolTip();
        private float _scale = 1f;
        private int _hover = -1;
        private string _label = "";
        private Rectangle[] _buttons = new Rectangle[3];
        private Rectangle _labelRect;

        private static readonly string[] Glyphs = { "", "", "" };   // ChevronLeft, ChevronRight, Cancel
        private static readonly string[] Names = { "Previous slide (Page Up)", "Next slide (Page Down)", "End slide show (Esc twice)" };
        private static readonly SlideAction[] Actions = { SlideAction.Previous, SlideAction.Next, SlideAction.End };

        public SlideControlBar()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
            SetStyle(ControlStyles.Selectable, false);
            TabStop = false;
            BackColor = Color.FromArgb(0x1F, 0x1F, 0x1F);
            Cursor = Cursors.Hand;
            AccessibleRole = AccessibleRole.ToolBar;
            AccessibleName = "Slide show controls";
        }

        public string SlideLabel
        {
            get => _label;
            set { _label = value ?? ""; Invalidate(); }
        }

        /// <summary>Sets the DPI scale (window DPI / 96) and returns the bar size in device pixels.</summary>
        public Size Measure(float scale)
        {
            _scale = scale <= 0 ? 1f : scale;
            int btn = Px(40), pad = Px(6);
            int labelW = string.IsNullOrEmpty(_label) ? 0 : TextRenderer.MeasureText(_label, LabelFont()).Width + Px(12);
            int x = pad;
            _buttons[0] = new Rectangle(x, pad, btn, btn); x += btn;
            _labelRect = new Rectangle(x, pad, labelW, btn); x += labelW;
            _buttons[1] = new Rectangle(x, pad, btn, btn); x += btn + Px(8);
            _buttons[2] = new Rectangle(x, pad, btn, btn); x += btn + pad;
            return new Size(x, btn + pad * 2);
        }

        private int Px(float dip) => (int)Math.Round(dip * _scale);
        private Font GlyphFont() => new Font(Theme.IconFont(8f).FontFamily, Px(14), GraphicsUnit.Pixel);
        private Font LabelFont() => new Font("Segoe UI", Px(13), GraphicsUnit.Pixel);

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
            using (var back = new SolidBrush(BackColor)) g.FillRectangle(back, ClientRectangle);
            using (var glyphFont = GlyphFont())
            using (var labelFont = LabelFont())
            {
                var center = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };
                for (int i = 0; i < 3; i++)
                {
                    if (i == _hover)
                        using (var hl = new SolidBrush(i == 2 ? Color.FromArgb(0xC4, 0x2B, 0x1C) : Color.FromArgb(0x3A, 0x3A, 0x3A)))
                        using (var path = Rounded(_buttons[i], Px(6))) g.FillPath(hl, path);
                    g.DrawString(Glyphs[i], glyphFont, Brushes.White, _buttons[i], center);
                }
                if (_labelRect.Width > 0)
                    using (var grey = new SolidBrush(Color.FromArgb(0xD0, 0xD0, 0xD0))) g.DrawString(_label, labelFont, grey, _labelRect, center);
            }
        }

        private static GraphicsPath Rounded(Rectangle r, int radius)
        {
            var p = new GraphicsPath();
            int d = radius * 2;
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }

        private int HitTest(Point p)
        {
            for (int i = 0; i < 3; i++) if (_buttons[i].Contains(p)) return i;
            return -1;
        }

        public bool IsHovered => _hover >= 0;

        protected override void OnMouseMove(MouseEventArgs e)
        {
            int h = HitTest(e.Location);
            if (h != _hover)
            {
                _hover = h;
                Invalidate();
                _tips.SetToolTip(this, h >= 0 ? Names[h] : null);
            }
            base.OnMouseMove(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            _hover = -1;
            Invalidate();
            base.OnMouseLeave(e);
        }

        protected override void OnMouseClick(MouseEventArgs e)
        {
            int h = HitTest(e.Location);
            if (h >= 0 && e.Button == MouseButtons.Left) ActionRequested?.Invoke(this, Actions[h]);
            base.OnMouseClick(e);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) _tips.Dispose();
            base.Dispose(disposing);
        }
    }
}
