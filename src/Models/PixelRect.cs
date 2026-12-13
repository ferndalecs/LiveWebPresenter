using System;

namespace LiveWebPresenter.Models
{
    /// <summary>An integer rectangle in device pixels.</summary>
    public struct PixelRect : IEquatable<PixelRect>
    {
        public int X, Y, Width, Height;
        public PixelRect(int x, int y, int width, int height) { X = x; Y = y; Width = width; Height = height; }
        public int Right => X + Width;
        public int Bottom => Y + Height;
        public bool IsEmpty => Width <= 0 || Height <= 0;
        public bool Equals(PixelRect o) => X == o.X && Y == o.Y && Width == o.Width && Height == o.Height;
        public override bool Equals(object obj) => obj is PixelRect r && Equals(r);
        public override int GetHashCode() => unchecked((((X * 397) ^ Y) * 397 ^ Width) * 397 ^ Height);
        public override string ToString() => $"[{X},{Y} {Width}x{Height}]";
    }

    /// <summary>A rectangle in PowerPoint points (1/72 inch).</summary>
    public struct PointRect
    {
        public double Left, Top, Width, Height;
        public PointRect(double l, double t, double w, double h) { Left = l; Top = t; Width = w; Height = h; }
        public override string ToString() => $"[{Left:0.#},{Top:0.#} {Width:0.#}x{Height:0.#}pt]";
    }
}
