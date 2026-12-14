using System;
using System.Runtime.InteropServices;

namespace ExcelAiAddin.Utils
{
    /// <summary>
    /// Clipboard helpers for image paste. Windows screen-capture tools
    /// (Win+Shift+S, Snipping Tool, etc.) put the image on the clipboard as PNG
    /// or CF_DIB, not as the traditional CF_BITMAP. Checking all common image
    /// formats and preferring the raw PNG bytes avoids a lossy bitmap round-trip.
    /// </summary>
    public static class ClipboardHelper
    {
        [DllImport("user32.dll")]
        private static extern bool OpenClipboard(IntPtr hWndNewOwner);
        [DllImport("user32.dll")]
        private static extern bool CloseClipboard();
        [DllImport("user32.dll")]
        private static extern IntPtr GetClipboardData(uint uFormat);
        [DllImport("user32.dll")]
        private static extern uint RegisterClipboardFormat(string lpszFormat);
        [DllImport("kernel32.dll")]
        private static extern IntPtr GlobalLock(IntPtr hMem);
        [DllImport("kernel32.dll")]
        private static extern bool GlobalUnlock(IntPtr hMem);
        [DllImport("kernel32.dll")]
        private static extern UIntPtr GlobalSize(IntPtr hMem);

        private const uint CF_BITMAP = 2;
        private const uint CF_DIB = 8;

        private static uint? _pngFormat;

        private static uint PngFormat
        {
            get
            {
                if (_pngFormat == null)
                    _pngFormat = RegisterClipboardFormat("PNG");
                return _pngFormat.Value;
            }
        }

        public static bool ClipboardHasImage()
        {
            try
            {
                if (System.Windows.Clipboard.ContainsImage())
                    return true;

                if (PngFormat == 0) return false;
                if (!OpenClipboard(IntPtr.Zero)) return false;
                try
                {
                    return GetClipboardData(PngFormat) != IntPtr.Zero;
                }
                finally
                {
                    CloseClipboard();
                }
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// Read the raw PNG bytes from the clipboard if a 'PNG' format is present.
        /// Returns null when the clipboard does not carry a PNG format.
        /// </summary>
        public static byte[] ReadClipboardPngBytes()
        {
            try
            {
                if (PngFormat == 0) return null;
                if (!OpenClipboard(IntPtr.Zero)) return null;
                try
                {
                    var data = GetClipboardData(PngFormat);
                    if (data == IntPtr.Zero) return null;

                    var ptr = GlobalLock(data);
                    if (ptr == IntPtr.Zero) return null;
                    try
                    {
                        var size = (long)GlobalSize(data);
                        if (size <= 0 || size > 256 * 1024 * 1024) return null;
                        var bytes = new byte[size];
                        Marshal.Copy(ptr, bytes, 0, (int)size);
                        return bytes;
                    }
                    finally
                    {
                        GlobalUnlock(data);
                    }
                }
                finally
                {
                    CloseClipboard();
                }
            }
            catch
            {
                return null;
            }
        }
    }
}
