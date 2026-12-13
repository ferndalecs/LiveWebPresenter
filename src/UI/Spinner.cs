using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace LiveWebPresenter.UI
{
    /// <summary>A small indeterminate progress ring.</summary>
    internal sealed class Spinner : Control
    {
        private readonly Timer _timer = new Timer { Interval = 33 };
        private float _angle;

        public Spinner()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.SupportsTransparentBackColor, true);
            Size = new Size(32, 32);
            _timer.Tick += (s, e) => { _angle = (_angle + 12) % 360; Invalidate(); };
            AccessibleRole = AccessibleRole.ProgressBar;
            AccessibleName = "Loading";
        }

        protected override void OnVisibleChanged(EventArgs e)
        {
            base.OnVisibleChanged(e);
            _timer.Enabled = Visible;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            int pad = 3, d = Math.Min(Width, Height) - pad * 2;
            using (var track = new Pen(Color.FromArgb(60, ForeColor), 3f))
            using (var arc = new Pen(Theme.Accent, 3f) { StartCap = LineCap.Round, EndCap = LineCap.Round })
            {
                e.Graphics.DrawEllipse(track, pad, pad, d, d);
                e.Graphics.DrawArc(arc, pad, pad, d, d, _angle, 100);
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) _timer.Dispose();
            base.Dispose(disposing);
        }
    }
}
