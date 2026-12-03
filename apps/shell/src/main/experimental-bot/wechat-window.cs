using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

// Capture the client surface of one visible WeChat window. The caller resolves
// the owner again for every frame. Never fall back to copying desktop pixels.
public static class WechatWindowImage
{
    [StructLayout(LayoutKind.Sequential)]
    struct Rect
    {
        public int Left, Top, Right, Bottom;
    }
    [DllImport("user32")]
    static extern bool GetClientRect(IntPtr window, out Rect rect);
    [DllImport("user32")]
    static extern bool PrintWindow(IntPtr window, IntPtr dc, uint flags);
    [DllImport("user32")]
    static extern bool IsWindowVisible(IntPtr window);
    [DllImport("user32")]
    static extern bool IsIconic(IntPtr window);
    [DllImport("user32")]
    static extern uint GetWindowThreadProcessId(IntPtr window, out uint owner);
    [DllImport("user32")]
    static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);
    [DllImport("user32")]
    static extern uint GetDpiForWindow(IntPtr window);
    public static double Scale(IntPtr window)
    {
        return GetDpiForWindow(window) / 96.0;
    }

    public static Bitmap Capture(IntPtr window, int owner)
    {
        uint pid;
        GetWindowThreadProcessId(window, out pid);
        if (pid != owner || !IsWindowVisible(window) || IsIconic(window))
            return null;
        IntPtr before = SetThreadDpiAwarenessContext(new IntPtr(-4));
        Bitmap image = null;
        try
        {
            Rect rect;
            if (!GetClientRect(window, out rect) || rect.Right < 460 || rect.Bottom < 360 ||
                (long)rect.Right * rect.Bottom > 12000000)
                return null;
            image = new Bitmap(rect.Right, rect.Bottom, PixelFormat.Format32bppRgb);
            bool ok;
            using (var g = Graphics.FromImage(image))
            {
                IntPtr dc = g.GetHdc();
                try
                {
                    ok = PrintWindow(window, dc, 3);
                }
                finally
                {
                    g.ReleaseHdc(dc);
                }
            }
            Rect after;
            GetWindowThreadProcessId(window, out pid);
            if (!ok || pid != owner || IsIconic(window) || !GetClientRect(window, out after) ||
                after.Right != rect.Right || after.Bottom != rect.Bottom)
                return null;
            var result = image;
            image = null;
            return result;
        }
        finally
        {
            if (image != null)
                image.Dispose();
            if (before != IntPtr.Zero)
                SetThreadDpiAwarenessContext(before);
        }
    }
}
