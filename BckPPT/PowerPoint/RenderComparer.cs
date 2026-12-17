using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using BckPPT.Models;

namespace BckPPT.PowerPoint;

/// <summary>같은 크기로 구운 두 PNG를 픽셀로 견준다. 같은 PowerPoint가 같은 쪽을 구우면 완전히 같다(2026-12-17 실측).</summary>
public static class RenderComparer
{
    /// <summary>색 값이 이만큼까지 다른 것은 같은 것으로 본다.</summary>
    public const int Tolerance = 2;

    /// <summary>다른 픽셀이 없으면 null.</summary>
    public static RenderDifference? Compare(string pngA, string pngB, float slideWidth, float slideHeight)
    {
        using var a = new Bitmap(pngA);
        using var b = new Bitmap(pngB);
        if (a.Size != b.Size) return new((long)a.Width * a.Height, 1, 0, 0, slideWidth, slideHeight);

        int width = a.Width, height = a.Height;
        var area = new Rectangle(0, 0, width, height);
        var dataA = a.LockBits(area, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
        var dataB = b.LockBits(area, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
        long different = 0;
        int left = width, top = height, right = -1, bottom = -1;
        try
        {
            var rowA = new byte[width * 4];
            var rowB = new byte[width * 4];
            for (int y = 0; y < height; y++)
            {
                Marshal.Copy(dataA.Scan0 + y * dataA.Stride, rowA, 0, rowA.Length);
                Marshal.Copy(dataB.Scan0 + y * dataB.Stride, rowB, 0, rowB.Length);
                if (rowA.AsSpan().SequenceEqual(rowB)) continue;
                for (int x = 0; x < width; x++)
                {
                    int i = x * 4;
                    if (Math.Abs(rowA[i] - rowB[i]) <= Tolerance && Math.Abs(rowA[i + 1] - rowB[i + 1]) <= Tolerance &&
                        Math.Abs(rowA[i + 2] - rowB[i + 2]) <= Tolerance && Math.Abs(rowA[i + 3] - rowB[i + 3]) <= Tolerance) continue;
                    different++;
                    left = Math.Min(left, x); right = Math.Max(right, x);
                    top = Math.Min(top, y); bottom = Math.Max(bottom, y);
                }
            }
        }
        finally { a.UnlockBits(dataA); b.UnlockBits(dataB); }
        if (different == 0) return null;
        double kx = slideWidth / width, ky = slideHeight / height;
        return new(different, (double)different / ((long)width * height),
            Math.Round(left * kx, 1), Math.Round(top * ky, 1), Math.Round((right - left + 1) * kx, 1), Math.Round((bottom - top + 1) * ky, 1));
    }
}
