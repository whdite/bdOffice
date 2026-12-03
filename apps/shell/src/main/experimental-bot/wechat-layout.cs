using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;

// Geometry of the rendered Windows chat. Inspect separator lines and solid
// message bubbles; OCR receives individual rectangles, never the full window.
public sealed class WechatBubble
{
    public Rectangle Bounds;
    public bool Outgoing;
    public string Pixels;
}
public sealed class WechatChatLayout
{
    public Rectangle Title, Send, Body;
    public string HeaderPixels;
    public List<WechatBubble> Bubbles = new List<WechatBubble>();
}
public sealed class WechatChatPixels
{
    readonly int w, h;
    readonly int[] pixels;
    readonly double scale;
    static int Red(int c)
    {
        return (c >> 16) & 255;
    }
    static int Green(int c)
    {
        return (c >> 8) & 255;
    }
    static int Blue(int c)
    {
        return c & 255;
    }
    static bool IsGreen(int c)
    {
        return Green(c) - Red(c) > 20 && Green(c) - Blue(c) > 20;
    }
    static bool Neutral(int c)
    {
        return Math.Abs(Red(c) - Green(c)) <= 10 && Math.Abs(Green(c) - Blue(c)) <= 10;
    }
    static int Difference(int a, int b)
    {
        return Math.Max(Math.Abs(Red(a) - Red(b)),
                        Math.Max(Math.Abs(Green(a) - Green(b)), Math.Abs(Blue(a) - Blue(b))));
    }
    int Px(double v)
    {
        return (int)Math.Round(v * scale);
    }
    int At(int x, int y)
    {
        return pixels[y * w + x];
    }

    public WechatChatPixels(Bitmap image, double dpiScale)
    {
        w = image.Width;
        h = image.Height;
        scale = Math.Min(3, Math.Max(.75, dpiScale));
        pixels = new int[w * h];
        var data =
            image.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppRgb);
        try
        {
            for (int y = 0; y < h; y++)
                Marshal.Copy(IntPtr.Add(data.Scan0, y * data.Stride), pixels, y * w, w);
        }
        finally
        {
            image.UnlockBits(data);
        }
        for (int i = 0; i < pixels.Length; i++)
            pixels[i] &= 0xffffff;
    }

    // A separator crosses the whole conversation pane, with its background on
    // both sides. Window chrome, text baselines and sidebar rules do not qualify.
    Rectangle Rule(int y, int minLeft, int maxLeft, int minRight)
    {
        int x = w * 3 / 4, c = At(x, y), above = At(x, y - 4), below = At(x, y + 4);
        if (!Neutral(c) || !Neutral(above) || Difference(above, below) > 3 || Difference(c, above) < 4 ||
            Difference(c, above) > 75)
            return Rectangle.Empty;
        int left = x, right = x + 1;
        while (left > 0 && At(left - 1, y) == c)
            left--;
        while (right < w && At(right, y) == c)
            right++;
        if (left < minLeft || left > maxLeft || right < minRight)
            return Rectangle.Empty;
        int flat = 0;
        for (int i = 1; i <= 12; i++)
        {
            int p = left + (right - left) * i / 13;
            if (Difference(At(p, y - 4), above) <= 4 && Difference(At(p, y + 4), below) <= 4)
                flat++;
        }
        return flat >= 10 ? new Rectangle(left, y, right - left, 1) : Rectangle.Empty;
    }

    IEnumerable<Rectangle> Panels(Rectangle area, int background)
    {
        var visited = new bool[area.Width * area.Height];
        var queue = new Queue<int>();
        for (int i = 0; i < visited.Length; i++)
        {
            if (visited[i])
                continue;
            visited[i] = true;
            int sx = i % area.Width, sy = i / area.Width, c = At(area.X + sx, area.Y + sy);
            if (!IsGreen(c) &&
                (!Neutral(c) || Difference(c, background) < 4 || Difference(c, background) > 110))
                continue;
            int minX = sx, maxX = sx, minY = sy, maxY = sy, count = 0;
            queue.Enqueue(i);
            while (queue.Count > 0)
            {
                int p = queue.Dequeue(), x = p % area.Width, y = p / area.Width;
                count++;
                minX = Math.Min(minX, x);
                maxX = Math.Max(maxX, x);
                minY = Math.Min(minY, y);
                maxY = Math.Max(maxY, y);
                if (x > 0)
                    Enqueue(p - 1, c, area, visited, queue);
                if (x + 1 < area.Width)
                    Enqueue(p + 1, c, area, visited, queue);
                if (y > 0)
                    Enqueue(p - area.Width, c, area, visited, queue);
                if (y + 1 < area.Height)
                    Enqueue(p + area.Width, c, area, visited, queue);
            }
            int width = maxX - minX + 1, height = maxY - minY + 1;
            if (width >= Px(14) && height >= Px(13) && count >= width * height * .52)
                yield return new Rectangle(area.X + minX, area.Y + minY, width, height);
        }
    }
    void Enqueue(int i, int color, Rectangle area, bool[] visited, Queue<int> queue)
    {
        if (visited[i] || At(area.X + i % area.Width, area.Y + i / area.Width) != color)
            return;
        visited[i] = true;
        queue.Enqueue(i);
    }
    string Signature(Rectangle area)
    {
        unchecked
        {
            ulong hash = 14695981039346656037UL;
            for (int y = area.Top; y < area.Bottom; y++)
            {
                for (int x = area.Left; x < area.Right; x++)
                    hash = (hash ^ (uint)At(x, y)) * 1099511628211UL;
            }
            return hash.ToString("x16");
        }
    }
    public string ViewStamp(WechatChatLayout layout)
    {
        return Signature(layout.Title) + Signature(layout.Send) + Signature(layout.Body);
    }

    public WechatChatLayout Inspect()
    {
        Rectangle top = Rectangle.Empty, bottom = Rectangle.Empty;
        for (int y = Px(32); y < Math.Min(h / 4, Px(156)); y++)
        {
            top = Rule(y, w / 10, w * 2 / 3, w * 92 / 100);
            if (!top.IsEmpty)
                break;
        }
        if (top.IsEmpty || top.Width < Px(255))
            return null;
        for (int y = Math.Max(top.Y + Px(80), h * 36 / 100); y < h - Px(64); y++)
        {
            bottom = Rule(y, top.Left, top.Left + Px(44), top.Right - Px(44));
            if (!bottom.IsEmpty)
                break;
        }
        if (bottom.IsEmpty)
            return null;
        int bg = At(top.Left + top.Width * 3 / 4, top.Y + 4);
        var sendArea = Rectangle.FromLTRB(Math.Max(top.Left, top.Right - Px(175)),
                                          Math.Max(bottom.Y + 4, h - Px(85)), top.Right - 3, h - 2);
        Rectangle send = Rectangle.Empty;
        foreach (var r in Panels(sendArea, bg))
        {
            if (r.Width >= Px(35) && r.Width <= Px(140) && r.Height >= Px(17) && r.Height <= Px(49) &&
                r.Width > r.Height * 1.4 && r.Left > sendArea.Left && r.Right < sendArea.Right &&
                r.Top > sendArea.Top && r.Bottom < sendArea.Bottom)
            {
                if (send.IsEmpty || r.Width > send.Width)
                    send = r;
            }
        }
        if (send.IsEmpty)
            return null;
        var title = Rectangle.FromLTRB(top.Left + Px(7), Math.Max(0, top.Y - Px(37)),
                                       top.Left + (int)(top.Width * .67), top.Y - Px(3));
        var layout = new WechatChatLayout { Title = title, Send = send,
                                            HeaderPixels = Signature(title) + Signature(send) };
        var body = Rectangle.FromLTRB(top.Left + 2, top.Y + 2, top.Right - 2, bottom.Y - 1);
        layout.Body = body;
        foreach (var r in Panels(body, bg))
        {
            if (r.Top <= body.Top || r.Bottom >= body.Bottom || r.Width > body.Width * .86 ||
                r.Height > body.Height * .90)
                continue;
            // A flat, padded chat bubble starts beside the avatar column. The
            // fill near the top edge also discriminates it from text and photos.
            int fill = At(r.Left + r.Width / 2, r.Top + Math.Min(r.Height / 4, Px(3)));
            bool own = IsGreen(fill);
            if (!own && (!Neutral(fill) || Difference(fill, bg) < 4))
                continue;
            int inset = own ? top.Right - r.Right : r.Left - top.Left;
            if (inset < Px(40) || inset > Px(105))
                continue;
            layout.Bubbles.Add(new WechatBubble { Bounds = r, Outgoing = own, Pixels = Signature(r) });
        }
        layout.Bubbles.Sort((a, b) => a.Bounds.Top.CompareTo(b.Bounds.Top));
        return layout;
    }

    // Windows OCR can omit a two-glyph disabled Send button. Compare its ink
    // to the fixed control labels rendered with the system UI font instead.
    static readonly List<bool[]> sendLabels = new List<bool[]>();
    static bool[] Ink(Bitmap image, Rectangle r)
    {
        int min = 255, max = 0;
        int[] gray = new int[r.Width * r.Height];
        for (int y = 0; y < r.Height; y++)
            for (int x = 0; x < r.Width; x++)
            {
                Color c = image.GetPixel(r.X + x, r.Y + y);
                int level = (c.R * 77 + c.G * 150 + c.B * 29) >> 8;
                gray[y * r.Width + x] = level;
                min = Math.Min(min, level);
                max = Math.Max(max, level);
            }
        if (max - min < 16)
            return null;
        int threshold = (min + max) / 2, dark = 0;
        foreach (int value in gray)
            if (value < threshold)
                dark++;
        bool darkInk = dark < gray.Length / 2;
        int l = r.Width, t = r.Height, b = -1, rr = -1;
        for (int y = 0; y < r.Height; y++)
            for (int x = 0; x < r.Width; x++)
                if ((gray[y * r.Width + x] < threshold) == darkInk)
                {
                    l = Math.Min(l, x);
                    t = Math.Min(t, y);
                    rr = Math.Max(rr, x);
                    b = Math.Max(b, y);
                }
        if (b - t < 5 || rr - l < b - t || rr - l > (b - t) * 4)
            return null;
        var mask = new bool[48 * 24];
        for (int y = 0; y < 24; y++)
            for (int x = 0; x < 48; x++)
            {
                int px = l + Math.Min(rr - l, (int)((x + .5) * (rr - l + 1) / 48));
                int py = t + Math.Min(b - t, (int)((y + .5) * (b - t + 1) / 24));
                mask[y * 48 + x] = (gray[py * r.Width + px] < threshold) == darkInk;
            }
        return mask;
    }
    static bool Nearby(bool[] mask, int i)
    {
        int x = i % 48;
        return mask[i] || (x > 0 && mask[i - 1]) || (x < 47 && mask[i + 1]) || (i >= 48 && mask[i - 48]) ||
               (i + 48 < mask.Length && mask[i + 48]);
    }
    public static bool IsSendButton(Bitmap image, Rectangle r)
    {
        r.Inflate(-3, -3);
        var observed = Ink(image, r);
        if (observed == null)
            return false;
        if (sendLabels.Count == 0)
        {
            foreach (string label in new[] { "发送", "發送", "Send" })
                foreach (string family in new[] { "Microsoft YaHei UI", "Segoe UI" })
                {
                    using (var bmp = new Bitmap(130, 56)) using (var g = Graphics.FromImage(bmp)) using (
                        var font = new Font(family, 24, GraphicsUnit.Pixel))
                    {
                        g.Clear(Color.White);
                        g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                        g.DrawString(label, font, Brushes.Black, 4, 4);
                        var ink = Ink(bmp, new Rectangle(0, 0, bmp.Width, bmp.Height));
                        if (ink != null)
                            sendLabels.Add(ink);
                    }
                }
        }
        foreach (var label in sendLabels)
        {
            int a = 0, b = 0, hitA = 0, hitB = 0, overlap = 0;
            for (int i = 0; i < observed.Length; i++)
            {
                if (observed[i])
                {
                    a++;
                    if (Nearby(label, i))
                        hitA++;
                }
                if (label[i])
                {
                    b++;
                    if (Nearby(observed, i))
                        hitB++;
                }
                if (observed[i] && label[i])
                    overlap++;
            }
            if (a > 0 && b > 0 && hitA >= a * .85 && hitB >= b * .85 && 2 * overlap >= (a + b) * .55)
                return true;
        }
        return false;
    }

    public static byte[] OcrCrop(Bitmap image, Rectangle rect, double factor, int pad)
    {
        // Pad and enlarge small UI text, including light disabled button labels.
        int inset = Math.Min(2, Math.Min(rect.Height, rect.Width) / 8);
        rect.Inflate(-inset, -inset);
        int width = (int)Math.Round(rect.Width * factor), height = (int)Math.Round(rect.Height * factor);
        using (var normalized = image.Clone(rect, PixelFormat.Format32bppRgb)) using (
            var crop = new Bitmap(
                width + 2 * pad, height + 2 * pad,
                PixelFormat.Format24bppRgb)) using (var g =
                                                        Graphics.FromImage(
                                                            crop)) using (var stream = new MemoryStream())
        {
            var bounds = new Rectangle(0, 0, rect.Width, rect.Height);
            var data = normalized.LockBits(bounds, ImageLockMode.ReadWrite, PixelFormat.Format32bppRgb);
            try
            {
                var buffer = new int[rect.Width * rect.Height];
                var levels = new int[256];
                Marshal.Copy(data.Scan0, buffer, 0, buffer.Length);
                for (int i = 0; i < buffer.Length; i++)
                {
                    int c = buffer[i];
                    buffer[i] = (Red(c) * 77 + Green(c) * 150 + Blue(c) * 29) >> 8;
                    levels[buffer[i]]++;
                }
                int bg = 0;
                for (int i = 1; i < 256; i++)
                    if (levels[i] > levels[bg])
                        bg = i;
                int contrast = bg < 128 ? 255 : 0, ink = 0, step = bg < 128 ? -1 : 1;
                while (contrast != bg && (ink += levels[contrast]) < Math.Max(2, buffer.Length / 150))
                    contrast += step;
                int span = Math.Max(18, Math.Abs(contrast - bg));
                for (int i = 0; i < buffer.Length; i++)
                {
                    int delta = bg < 128 ? buffer[i] - bg : bg - buffer[i];
                    int v = 255 - Math.Min(255, Math.Max(0, delta) * 255 / span);
                    buffer[i] = v * 0x010101;
                }
                Marshal.Copy(buffer, 0, data.Scan0, buffer.Length);
            }
            finally
            {
                normalized.UnlockBits(data);
            }
            g.Clear(Color.White);
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.DrawImage(normalized, new Rectangle(pad, pad, width, height), bounds, GraphicsUnit.Pixel);
            crop.Save(stream, ImageFormat.Png);
            return stream.ToArray();
        }
    }
}
