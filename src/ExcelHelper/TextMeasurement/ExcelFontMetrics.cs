/*
 * Copyright (C) 2004-2026 AMain.com, Inc.
 * All Rights Reserved
 *
 * See LICENSE.txt for details or visit http://www.opensource.org/licenses/ms-pl.html for MS-PL and http://opensource.org/licenses/Apache-2.0 for Apache 2.0.
 */

using System;
using System.Collections.Concurrent;
using System.Globalization;

namespace ExcelHelper.TextMeasurement
{
    /// <summary>
    /// Measures text in a font the way Excel does when it auto fits a column, using the built in
    /// <see cref="FontWidthTable"/> so it works on any operating system without the fonts installed.
    /// All sizes are in pixels at 96 DPI and 100% zoom.
    /// </summary>
    internal sealed class ExcelFontMetrics
    {
        /// <summary>
        /// Face used for fonts that are not in the table. It is the default font in Excel 2007 to 2021.
        /// </summary>
        public const string FallbackFace = "Calibri";

        // Excel's AutoFit width is a little wider than the GDI width of the text, plus padding, plus up to 2 more
        // pixels for short text that tapers off by about 9 digits wide. Fitted to Excel 365 AutoFit on 4,608 cells
        // in 8 fonts, 8 sizes from 8 to 20 pt, and regular, bold and italic styles, with Calibri 11 as the default
        // font: the mean error is 0.2 pixels and 96% are within a pixel. ExcelAutoFitWidths.tsv in the tests has the
        // measurements.
        private const double ExcelTextScale = 1.035;
        private const double ExcelRounding = 0.1;
        private const double ShortTextExtra = 2;
        private const double ShortTextTaperPerDigit = 0.22;

        // Excel measures East Asian characters with a fallback font about 7% wider than the em height
        private const double WideCharacterScale = 1.07;

        private static readonly ConcurrentDictionary<string, ExcelFontMetrics> Cache =
            new ConcurrentDictionary<string, ExcelFontMetrics>(StringComparer.OrdinalIgnoreCase);

        private readonly FontWidthTable _table;
        private readonly FontFaceWidths _face;
        private readonly int _tablePixelHeight;
        private readonly double _scale;

        /// <summary>
        /// Creates the metrics for a font
        /// </summary>
        /// <param name="table">Table of character widths</param>
        /// <param name="fontName">Font name</param>
        /// <param name="points">Font size in points</param>
        /// <param name="bold">True for bold</param>
        /// <param name="italic">True for italic</param>
        public ExcelFontMetrics(
            FontWidthTable table,
            string fontName,
            double points,
            bool bold,
            bool italic)
        {
            _table = table ?? throw new ArgumentNullException(nameof(table));
            if (double.IsNaN(points) || points <= 0) {
                throw new ArgumentOutOfRangeException(nameof(points), points, "The font size must be positive.");
            }
            _face = table.Find(fontName, bold, italic);
            IsKnownFace = _face != null;
            if (_face == null) {
                _face = table.Find(FallbackFace, bold, italic) ?? FirstFace(table, bold, italic);
            }

            // GDI fonts are a whole number of pixels high. Sizes outside the table are scaled from the nearest size.
            PixelHeight = Math.Max(1, (int)Math.Round(points * 96 / 72, MidpointRounding.AwayFromZero));
            _tablePixelHeight = Math.Min(Math.Max(PixelHeight, table.MinPixelHeight), table.MaxPixelHeight);
            _scale = (double)PixelHeight / _tablePixelHeight;
            LineHeight = points * 96 / 72 * _face.LineHeight;
            CellHeight = Scale(_face.GetCellHeight(_tablePixelHeight));

            var digits = 0;
            for (var c = '0'; c <= '9'; c++) {
                digits = Math.Max(digits, TableWidth(c));
            }
            MaxDigitWidth = Scale(digits);

            // Excel pads by 2 * ceil(digit width / 4) + 1, which is the familiar 5 pixels for Calibri 11. Italic
            // text overhangs to the right, so Excel adds more for it as the font gets taller.
            Padding = 2 * ((MaxDigitWidth + 3) / 4) + 1;
            if (italic) {
                Padding += 2 * (CellHeight / 6);
            }
        }

        /// <summary>
        /// Gets the metrics for a font from the default table, cached
        /// </summary>
        /// <param name="fontName">Font name</param>
        /// <param name="points">Font size in points</param>
        /// <param name="bold">True for bold</param>
        /// <param name="italic">True for italic</param>
        /// <returns>Metrics for the font</returns>
        public static ExcelFontMetrics Get(
            string fontName,
            double points,
            bool bold,
            bool italic)
        {
            var key = string.Concat(fontName?.Trim(), "|", points.ToString("R", CultureInfo.InvariantCulture), "|",
                bold ? "B" : "", italic ? "I" : "");
            return Cache.GetOrAdd(key, k => new ExcelFontMetrics(FontWidthTable.Default, fontName, points, bold, italic));
        }

        /// <summary>
        /// Gets a value indicating if the font is in the table. Otherwise the widths are for <see cref="FallbackFace"/>.
        /// </summary>
        public bool IsKnownFace { get; }

        /// <summary>
        /// Gets the height of the font in pixels
        /// </summary>
        public int PixelHeight { get; }

        /// <summary>
        /// Gets the GDI cell height of the font in pixels
        /// </summary>
        public int CellHeight { get; }

        /// <summary>
        /// Gets the height of a line of text in pixels, as System.Drawing measures it
        /// </summary>
        public double LineHeight { get; }

        /// <summary>
        /// Gets the width of the widest digit in pixels, which Excel uses as its unit of column width
        /// </summary>
        public int MaxDigitWidth { get; }

        /// <summary>
        /// Gets the padding in pixels Excel adds to the text width when it auto fits a column
        /// </summary>
        public int Padding { get; }

        /// <summary>
        /// Measures the width of the text as GDI would. Excel shows a cell on one line unless it wraps text, which
        /// the writers never turn on, so tabs and line breaks are measured as the boxes GDI draws for them.
        /// </summary>
        /// <param name="text">Text to measure</param>
        /// <returns>Width in pixels</returns>
        public int MeasureText(
            string text)
        {
            if (string.IsNullOrEmpty(text)) {
                return 0;
            }

            // Sum the widths at the table size, then scale once so rounding errors do not add up
            var tableWidth = 0;
            var wide = 0;
            for (var i = 0; i < text.Length; i++) {
                var c = text[i];
                if (char.IsHighSurrogate(c) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1])) {
                    // Characters outside the basic plane are mostly emoji and rare CJK ideographs
                    wide++;
                    i++;
                } else if (IsWide(c)) {
                    wide++;
                } else {
                    tableWidth += TableWidth(c);
                }
            }
            return Scale(tableWidth) + wide * (int)Math.Round(PixelHeight * WideCharacterScale, MidpointRounding.AwayFromZero);
        }

        /// <summary>
        /// Gets the column width in pixels Excel chooses when it auto fits text in this font
        /// </summary>
        /// <param name="text">Text in the cell</param>
        /// <returns>Column width in pixels, or 0 if there is no text</returns>
        public int AutoFitWidth(
            string text)
        {
            var textWidth = MeasureText(text);
            if (textWidth == 0) {
                return 0;
            }
            var shortTextExtra = Math.Max(0, ShortTextExtra - ShortTextTaperPerDigit * textWidth / MaxDigitWidth);
            return (int)Math.Floor(textWidth * ExcelTextScale + Padding + shortTextExtra + ExcelRounding);
        }

        /// <summary>
        /// Converts a column width in pixels to the width Excel stores in the file, in characters of the
        /// workbook's default font, rounded down to 1/256 of a character as Excel does
        /// </summary>
        /// <param name="pixels">Column width in pixels</param>
        /// <param name="defaultFont">Metrics of the workbook's default font</param>
        /// <returns>Width in characters</returns>
        public static double PixelsToColumnWidth(
            double pixels,
            ExcelFontMetrics defaultFont)
        {
            return Math.Truncate(Math.Max(0, pixels) * 256 / defaultFont.MaxDigitWidth) / 256;
        }

        private int TableWidth(
            char c)
        {
            var index = _table.IndexOf(c);
            if (index >= 0) {
                return _face.GetWidth(_tablePixelHeight, index);
            }
            if (c < ' ' || IsZeroWidth(c)) {
                return 0;
            }

            // Not in the table. Most other scripts are about as wide as digits.
            return _face.GetWidth(_tablePixelHeight, _table.IndexOf('0'));
        }

        private int Scale(
            int tableValue)
        {
            return _tablePixelHeight == PixelHeight
                ? tableValue
                : (int)Math.Round(tableValue * _scale, MidpointRounding.AwayFromZero);
        }

        private static bool IsZeroWidth(
            char c)
        {
            switch (CharUnicodeInfo.GetUnicodeCategory(c)) {
                case UnicodeCategory.NonSpacingMark:
                case UnicodeCategory.EnclosingMark:
                case UnicodeCategory.Format:
                    return true;
                default:
                    return false;
            }
        }

        /// <summary>
        /// True for East Asian characters, which are about an em wide
        /// </summary>
        private static bool IsWide(
            char c)
        {
            return c >= 'ᄀ' && c <= 'ᅟ' ||   // Hangul Jamo
                c >= '⺀' && c <= '꓏' ||      // CJK radicals and symbols, kana, CJK ideographs, Yi
                c >= '가' && c <= '힣' ||      // Hangul syllables
                c >= '豈' && c <= '﫿' ||      // CJK compatibility ideographs
                c >= '︰' && c <= '﹏' ||      // CJK compatibility forms
                c >= '＀' && c <= '｠' ||      // Fullwidth forms
                c >= '￠' && c <= '￦';
        }

        private static FontFaceWidths FirstFace(
            FontWidthTable table,
            bool bold,
            bool italic)
        {
            foreach (var name in table.FaceNames) {
                return table.Find(name, bold, italic);
            }
            throw new InvalidOperationException("The font width table is empty.");
        }
    }
}
