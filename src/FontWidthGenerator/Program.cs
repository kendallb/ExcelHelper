/*
 * Copyright (C) 2004-2026 AMain.com, Inc.
 * All Rights Reserved
 *
 * See LICENSE.txt for details or visit http://www.opensource.org/licenses/ms-pl.html for MS-PL and http://opensource.org/licenses/Apache-2.0 for Apache 2.0.
 */

using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using ExcelHelper.TextMeasurement;

namespace FontWidthGenerator
{
    /// <summary>
    /// Measures the fonts installed on this machine with GDI, the way Excel does, and writes the font width table
    /// that ExcelHelper embeds to size columns. Run it on Windows from the src folder:
    ///   dotnet run --project FontWidthGenerator -- ExcelHelper\TextMeasurement\FontWidths.bin
    /// </summary>
    internal static class Program
    {
        // Common fonts for spreadsheets. Fonts not installed here are skipped with a warning.
        private static readonly string[] Faces = {
            "Arial", "Arial Narrow", "Calibri", "Calibri Light", "Cambria", "Consolas", "Courier New", "Georgia",
            "Segoe UI", "Tahoma", "Times New Roman", "Verdana",
        };

        // 6 pt to 36 pt at 96 DPI. Other sizes are scaled from the nearest one.
        private const int MinPixelHeight = 8;
        private const int MaxPixelHeight = 48;

        private static int Main(
            string[] args)
        {
            if (args.Length != 1) {
                Console.Error.WriteLine("Usage: FontWidthGenerator <output file>");
                return 2;
            }

            var characters = FontWidthTable.StandardCharacters();
            var faces = new List<FontFaceWidths>();
            foreach (var name in Faces) {
                if (!Gdi.IsInstalled(name)) {
                    Console.Error.WriteLine($"warning: {name} is not installed, skipping it");
                    continue;
                }
                for (var style = 0; style < FontWidthTable.StyleCount; style++) {
                    faces.Add(Measure(name, (style & 1) != 0, (style & 2) != 0, characters));
                }
            }
            var table = new FontWidthTable(characters, MinPixelHeight, MaxPixelHeight, faces);

            // Write it, read it back and check every value survived the round trip
            byte[] bytes;
            using (var stream = new MemoryStream()) {
                table.Write(stream);
                bytes = stream.ToArray();
            }
            var copy = FontWidthTable.Read(new MemoryStream(bytes));
            foreach (var face in faces) {
                var other = copy.Find(face.Name, face.Bold, face.Italic);
                if (other == null || other.LineHeight != face.LineHeight) {
                    throw new InvalidOperationException($"Round trip failed for {face.Name}");
                }
                for (var px = MinPixelHeight; px <= MaxPixelHeight; px++) {
                    if (other.GetCellHeight(px) != face.GetCellHeight(px) ||
                        Enumerable.Range(0, characters.Length).Any(i => other.GetWidth(px, i) != face.GetWidth(px, i))) {
                        throw new InvalidOperationException($"Round trip failed for {face.Name} at {px} px");
                    }
                }
            }

            File.WriteAllBytes(args[0], bytes);
            Console.WriteLine($"Wrote {faces.Count / FontWidthTable.StyleCount} faces, {characters.Length} characters, " +
                $"{MinPixelHeight}-{MaxPixelHeight} px to {args[0]} ({bytes.Length:N0} bytes)");
            return 0;
        }

        private static FontFaceWidths Measure(
            string name,
            bool bold,
            bool italic,
            char[] characters)
        {
            var sizeCount = MaxPixelHeight - MinPixelHeight + 1;
            var cellHeights = new byte[sizeCount];
            var widths = new byte[sizeCount][];
            for (var px = MinPixelHeight; px <= MaxPixelHeight; px++) {
                var row = new byte[characters.Length];
                cellHeights[px - MinPixelHeight] = checked((byte)Gdi.Measure(name, px, bold, italic, characters, row));
                widths[px - MinPixelHeight] = row;
            }
            return new FontFaceWidths(name, bold, italic, LineHeight(name, bold, italic), MinPixelHeight, cellHeights, widths);
        }

        /// <summary>
        /// Height of a line of text as a fraction of the em height: the cell ascent plus descent, without the line
        /// gap. That is the height System.Drawing's MeasureString gives, which ClosedXML used to size rows. GDI+
        /// substitutes the regular style when a face has no real bold or italic.
        /// </summary>
        private static float LineHeight(
            string name,
            bool bold,
            bool italic)
        {
            using (var family = new FontFamily(name)) {
                var style = (bold ? FontStyle.Bold : FontStyle.Regular) | (italic ? FontStyle.Italic : FontStyle.Regular);
                if (!family.IsStyleAvailable(style)) {
                    style = FontStyle.Regular;
                }
                return (float)(family.GetCellAscent(style) + family.GetCellDescent(style)) / family.GetEmHeight(style);
            }
        }
    }

    /// <summary>
    /// Plain GDI text measurement, which is what Excel uses to size columns
    /// </summary>
    internal static class Gdi
    {
        [StructLayout(LayoutKind.Sequential)]
        private struct Size
        {
            public int cx;
            public int cy;
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct TextMetric
        {
            public int tmHeight, tmAscent, tmDescent, tmInternalLeading, tmExternalLeading, tmAveCharWidth,
                tmMaxCharWidth, tmWeight, tmOverhang, tmDigitizedAspectX, tmDigitizedAspectY;
            public char tmFirstChar, tmLastChar, tmDefaultChar, tmBreakChar;
            public byte tmItalic, tmUnderlined, tmStruckOut, tmPitchAndFamily, tmCharSet;
        }

        private const uint DefaultCharset = 1;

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
        private static extern bool GetTextMetricsW(IntPtr hdc, out TextMetric metric);

        [DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetTextFaceW(IntPtr hdc, int count, [Out] char[] faceName);

        /// <summary>
        /// Measures each character in a font, and returns the cell height of the font
        /// </summary>
        public static int Measure(
            string face,
            int pixelHeight,
            bool bold,
            bool italic,
            char[] characters,
            byte[] widths)
        {
            return WithFont(face, pixelHeight, bold, italic, dc => {
                for (var i = 0; i < characters.Length; i++) {
                    if (!GetTextExtentPoint32W(dc, characters[i].ToString(), 1, out var size)) {
                        throw new InvalidOperationException($"GetTextExtentPoint32 failed for {face}");
                    }
                    widths[i] = checked((byte)size.cx);
                }
                GetTextMetricsW(dc, out var metric);
                return metric.tmHeight;
            });
        }

        /// <summary>
        /// Checks that GDI selects the face itself rather than a substitute
        /// </summary>
        public static bool IsInstalled(
            string face)
        {
            return WithFont(face, 15, false, false, dc => {
                var buffer = new char[64];
                GetTextFaceW(dc, buffer.Length, buffer);
                return string.Equals(new string(buffer).TrimEnd('\0'), face, StringComparison.OrdinalIgnoreCase);
            });
        }

        private static T WithFont<T>(
            string face,
            int pixelHeight,
            bool bold,
            bool italic,
            Func<IntPtr, T> action)
        {
            var font = CreateFontW(-pixelHeight, 0, 0, 0, bold ? 700 : 400, italic ? 1u : 0u, 0, 0, DefaultCharset, 0, 0, 0, 0, face);
            var dc = CreateCompatibleDC(IntPtr.Zero);
            var old = SelectObject(dc, font);
            try {
                return action(dc);
            } finally {
                SelectObject(dc, old);
                DeleteObject(font);
                DeleteDC(dc);
            }
        }
    }
}
