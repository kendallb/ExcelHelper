/*
 * Copyright (C) 2004-2026 AMain.com, Inc.
 * All Rights Reserved
 *
 * See LICENSE.txt for details or visit http://www.opensource.org/licenses/ms-pl.html for MS-PL and http://opensource.org/licenses/Apache-2.0 for Apache 2.0.
 */

using System;
using System.Runtime.InteropServices;

namespace ExcelHelper.Tests.TextMeasurement
{
    /// <summary>
    /// Measures text with Windows GDI, which is what Excel uses and what the font width table was generated from.
    /// Windows only.
    /// </summary>
    internal sealed class GdiText : IDisposable
    {
        [StructLayout(LayoutKind.Sequential)]
        private struct Size
        {
            public int cx;
            public int cy;
        }

        private readonly IntPtr _dc;
        private readonly IntPtr _font;
        private readonly IntPtr _oldFont;

        [DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr CreateFontW(int height, int width, int escapement, int orientation, int weight,
            uint italic, uint underline, uint strikeOut, uint charSet, uint outPrecision, uint clipPrecision,
            uint quality, uint pitchAndFamily, string faceName);

        [DllImport("gdi32.dll")] private static extern IntPtr CreateCompatibleDC(IntPtr hdc);
        [DllImport("gdi32.dll")] private static extern IntPtr SelectObject(IntPtr hdc, IntPtr obj);
        [DllImport("gdi32.dll")] private static extern bool DeleteObject(IntPtr obj);
        [DllImport("gdi32.dll")] private static extern bool DeleteDC(IntPtr hdc);

        [DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
        private static extern bool GetTextExtentPoint32W(IntPtr hdc, string text, int length, out Size size);

        [DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetTextFaceW(IntPtr hdc, int count, [Out] char[] faceName);

        /// <summary>
        /// Selects a font into a memory device context
        /// </summary>
        public GdiText(
            string face,
            int pixelHeight,
            bool bold,
            bool italic)
        {
            _font = CreateFontW(-pixelHeight, 0, 0, 0, bold ? 700 : 400, italic ? 1u : 0u, 0, 0, 1, 0, 0, 0, 0, face);
            _dc = CreateCompatibleDC(IntPtr.Zero);
            _oldFont = SelectObject(_dc, _font);
            var buffer = new char[64];
            GetTextFaceW(_dc, buffer.Length, buffer);
            IsInstalled = string.Equals(new string(buffer).TrimEnd('\0'), face, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Gets a value indicating if GDI selected the face itself rather than a substitute
        /// </summary>
        public bool IsInstalled { get; }

        /// <summary>
        /// Gets the width of the text in pixels
        /// </summary>
        public int Measure(
            string text)
        {
            if (!GetTextExtentPoint32W(_dc, text, text.Length, out var size)) {
                throw new InvalidOperationException("GetTextExtentPoint32 failed");
            }
            return size.cx;
        }

        public void Dispose()
        {
            SelectObject(_dc, _oldFont);
            DeleteObject(_font);
            DeleteDC(_dc);
        }
    }
}
