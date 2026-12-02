/*
 * Copyright (C) 2004-2026 AMain.com, Inc.
 * All Rights Reserved
 *
 * See LICENSE.txt for details or visit http://www.opensource.org/licenses/ms-pl.html for MS-PL and http://opensource.org/licenses/Apache-2.0 for Apache 2.0.
 */

using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using ExcelHelper.TextMeasurement;
using NUnit.Framework;

namespace ExcelHelper.Tests.TextMeasurement
{
    [TestFixture]
    public class ExcelFontMetricsTests
    {
        private static ExcelFontMetrics Calibri11 => ExcelFontMetrics.Get("Calibri", 11, false, false);

        [Test]
        public void MatchesExcelAutoFitTest()
        {
            // Every width Excel 365 AutoFit chose in the calibration, against the width we work out
            var path = Path.Combine(TestContext.CurrentContext.TestDirectory, "TextMeasurement", "ExcelAutoFitWidths.tsv");
            var cases = File.ReadAllLines(path, Encoding.UTF8)
                .Where(line => !line.StartsWith("#"))
                .Skip(1)
                .Select(line => line.Split('\t'))
                .Select(f => new {
                    Font = f[0],
                    Size = double.Parse(f[1], CultureInfo.InvariantCulture),
                    Bold = f[2] == "1",
                    Italic = f[3] == "1",
                    Text = f[4],
                    Excel = int.Parse(f[5], CultureInfo.InvariantCulture),
                })
                .ToList();
            Assert.That(cases, Has.Count.EqualTo(4608));

            var errors = cases.Select(c => ExcelFontMetrics.Get(c.Font, c.Size, c.Bold, c.Italic).AutoFitWidth(c.Text) - c.Excel).ToList();
            var meanError = errors.Average(e => Math.Abs(e));
            var withinOnePixel = errors.Count(e => Math.Abs(e) <= 1) / (double)errors.Count;
            Assert.Multiple(() => {
                Assert.That(meanError, Is.LessThan(0.25), "mean error in pixels");
                Assert.That(withinOnePixel, Is.GreaterThan(0.95), "share within one pixel");
                Assert.That(errors.Min(), Is.GreaterThanOrEqualTo(-3), "narrowest");
                Assert.That(errors.Max(), Is.LessThanOrEqualTo(3), "widest");
            });
        }

        [Test]
        public void Calibri11MetricsTest()
        {
            var font = Calibri11;
            Assert.Multiple(() => {
                Assert.That(font.IsKnownFace, Is.True);
                Assert.That(font.PixelHeight, Is.EqualTo(15));
                Assert.That(font.MaxDigitWidth, Is.EqualTo(7));
                Assert.That(font.Padding, Is.EqualTo(5));
                Assert.That(font.CellHeight, Is.EqualTo(18));
                Assert.That(font.LineHeight, Is.EqualTo(11 * 96 / 72.0 * 2500 / 2048).Within(0.01));
            });
        }

        [TestCase("Calibri", 11, false, false, "Order Number", 98)]
        [TestCase("Calibri", 11, false, false, "1", 14)]
        [TestCase("Calibri", 11, false, false, "The quick brown fox jumps over the lazy dog", 288)]
        [TestCase("Calibri", 11, true, false, "WWWWWWWWWW", 150)]
        [TestCase("Arial", 10, false, false, "Jane Smith", 72)]
        [TestCase("Verdana", 12, true, false, "Order Number", 138)]
        [TestCase("Times New Roman", 14, false, true, "Description", 104)]
        public void AutoFitWidthTest(
            string font,
            double size,
            bool bold,
            bool italic,
            string text,
            int excelWidth)
        {
            // Widths Excel 365 AutoFit chose for these cells
            var width = ExcelFontMetrics.Get(font, size, bold, italic).AutoFitWidth(text);
            Assert.That(width, Is.EqualTo(excelWidth).Within(1));
        }

        [Test]
        public void NoTextTest()
        {
            Assert.That(Calibri11.AutoFitWidth(null), Is.EqualTo(0));
            Assert.That(Calibri11.AutoFitWidth(""), Is.EqualTo(0));
            Assert.That(Calibri11.MeasureText(null), Is.EqualTo(0));
        }

        [Test]
        public void ItalicPaddingTest()
        {
            // Italic text leans past its last character, and Excel pads more for it as the font gets taller
            Assert.That(ExcelFontMetrics.Get("Calibri", 11, false, true).Padding, Is.EqualTo(11));
            Assert.That(ExcelFontMetrics.Get("Calibri", 20, false, true).Padding, Is.EqualTo(19));
            Assert.That(ExcelFontMetrics.Get("Calibri", 20, false, false).Padding, Is.EqualTo(9));
        }

        [Test]
        public void ControlCharactersTest()
        {
            // Without wrapping, Excel shows a cell on one line and GDI draws tabs and line breaks as boxes. These are
            // the widths Excel 365 AutoFit picks, in pixels.
            Assert.That(Calibri11.AutoFitWidth("a longer lineshort"), Is.EqualTo(117));
            Assert.That(Calibri11.AutoFitWidth("a longer line\nshort"), Is.EqualTo(126));
            Assert.That(Calibri11.AutoFitWidth("a longer line\tshort"), Is.EqualTo(126));
            Assert.That(Calibri11.AutoFitWidth("a longer line\rshort"), Is.EqualTo(117));
            var arial = ExcelFontMetrics.Get("Arial", 11, false, false);
            Assert.That(arial.AutoFitWidth("a longer lineshort"), Is.EqualTo(119).Within(1));
            Assert.That(arial.AutoFitWidth("a longer line\rshort"), Is.EqualTo(131).Within(1));
            var verdana = ExcelFontMetrics.Get("Verdana", 11, false, false);
            Assert.That(verdana.AutoFitWidth("a longer lineshort"), Is.EqualTo(139).Within(1));
            Assert.That(verdana.AutoFitWidth("a longer line\nshort"), Is.EqualTo(155).Within(1));

            // Other control characters cannot be in a cell, and have no width
            Assert.That(Calibri11.MeasureText("a\u0001b"), Is.EqualTo(Calibri11.MeasureText("ab")));
        }

        [Test]
        public void WidthIsSumOfCharactersTest()
        {
            var font = Calibri11;
            Assert.That(font.MeasureText("AVATAR"), Is.EqualTo("AVATAR".Sum(c => font.MeasureText(c.ToString()))));
            Assert.That(font.MeasureText("0"), Is.EqualTo(7));
        }

        [Test]
        public void UnknownFontUsesCalibriTest()
        {
            var unknown = ExcelFontMetrics.Get("No Such Font", 11, true, false);
            var calibri = ExcelFontMetrics.Get("Calibri", 11, true, false);
            Assert.That(unknown.IsKnownFace, Is.False);
            Assert.That(unknown.MeasureText("Order Number"), Is.EqualTo(calibri.MeasureText("Order Number")));
            Assert.That(ExcelFontMetrics.Get(null, 11, false, false).IsKnownFace, Is.False);
        }

        [Test]
        public void FontNameIgnoresCaseAndSpacesTest()
        {
            var font = ExcelFontMetrics.Get("  times new roman ", 12, false, false);
            Assert.That(font.IsKnownFace, Is.True);
            Assert.That(font.MeasureText("Order Number"),
                Is.EqualTo(ExcelFontMetrics.Get("Times New Roman", 12, false, false).MeasureText("Order Number")));
        }

        [Test]
        public void StylesDifferTest()
        {
            const string text = "Order Number";
            var regular = ExcelFontMetrics.Get("Arial", 10, false, false).MeasureText(text);
            var bold = ExcelFontMetrics.Get("Arial", 10, true, false).MeasureText(text);
            Assert.That(bold, Is.GreaterThan(regular));
        }

        [Test]
        public void WideCharactersTest()
        {
            // East Asian characters are about 7% wider than the font is high, which is 15 pixels for Calibri 11
            var font = Calibri11;
            Assert.That(font.MeasureText("日"), Is.EqualTo(16));
            Assert.That(font.MeasureText("日本語"), Is.EqualTo(48));
            Assert.That(font.MeasureText("한"), Is.EqualTo(16));
            Assert.That(font.MeasureText("Ａ"), Is.EqualTo(16));

            // A surrogate pair is one character
            Assert.That(font.MeasureText("\U0001F600"), Is.EqualTo(16));
            Assert.That(font.MeasureText("a\U0001F600b"), Is.EqualTo(font.MeasureText("ab") + 16));

            // A lone surrogate is not wide
            Assert.That(font.MeasureText("\uD83D"), Is.EqualTo(font.MeasureText("0")));
        }

        [Test]
        public void ZeroWidthCharactersTest()
        {
            var font = Calibri11;
            Assert.That(font.MeasureText("é"), Is.EqualTo(font.MeasureText("e")), "combining accent");
            Assert.That(font.MeasureText("a​b"), Is.EqualTo(font.MeasureText("ab")), "zero width space");
        }

        [Test]
        public void OtherScriptsUseDigitWidthTest()
        {
            // Hebrew is not in the table
            var font = Calibri11;
            Assert.That(font.MeasureText("שלום"), Is.EqualTo(4 * font.MaxDigitWidth));
        }

        [Test]
        public void SizesOutsideTableAreScaledTest()
        {
            // The table covers 8 to 48 pixels, which is 6 to 36 points
            var at36 = ExcelFontMetrics.Get("Calibri", 36, false, false);
            var at72 = ExcelFontMetrics.Get("Calibri", 72, false, false);
            Assert.That(at72.PixelHeight, Is.EqualTo(96));
            Assert.That(at72.MeasureText("0123456789"), Is.EqualTo(2 * at36.MeasureText("0123456789")));
            Assert.That(at72.MaxDigitWidth, Is.EqualTo(2 * at36.MaxDigitWidth));

            var at6 = ExcelFontMetrics.Get("Calibri", 6, false, false);
            var at3 = ExcelFontMetrics.Get("Calibri", 3, false, false);
            Assert.That(at3.PixelHeight, Is.EqualTo(4));
            Assert.That(at3.MeasureText("0123456789"), Is.EqualTo((int)Math.Round(at6.MeasureText("0123456789") / 2.0, MidpointRounding.AwayFromZero)));

            // Tiny fonts are at least a pixel high
            Assert.That(ExcelFontMetrics.Get("Calibri", 0.1, false, false).PixelHeight, Is.EqualTo(1));
        }

        [Test]
        public void PointsRoundToPixelsTest()
        {
            // GDI fonts are a whole number of pixels high: 10.5 pt is 14 px and 11 pt is 14.67 px, rounded to 15
            Assert.That(ExcelFontMetrics.Get("Calibri", 10.5, false, false).PixelHeight, Is.EqualTo(14));
            Assert.That(ExcelFontMetrics.Get("Calibri", 11.25, false, false).PixelHeight, Is.EqualTo(15));
            Assert.That(ExcelFontMetrics.Get("Calibri", 7.5, false, false).PixelHeight, Is.EqualTo(10));
        }

        [TestCase(0)]
        [TestCase(-1)]
        [TestCase(double.NaN)]
        public void InvalidSizeTest(
            double points)
        {
            Assert.Throws<ArgumentOutOfRangeException>(() => ExcelFontMetrics.Get("Calibri", points, false, false));
        }

        [Test]
        public void NullTableTest()
        {
            Assert.Throws<ArgumentNullException>(() => new ExcelFontMetrics(null, "Calibri", 11, false, false));
        }

        [Test]
        public void CachedTest()
        {
            Assert.That(ExcelFontMetrics.Get("Calibri", 11, false, false), Is.SameAs(ExcelFontMetrics.Get("calibri", 11, false, false)));
            Assert.That(ExcelFontMetrics.Get("Calibri", 11, false, false), Is.Not.SameAs(ExcelFontMetrics.Get("Calibri", 11, true, false)));
            Assert.That(ExcelFontMetrics.Get("Calibri", 11, false, false), Is.Not.SameAs(ExcelFontMetrics.Get("Calibri", 11, false, true)));
            Assert.That(ExcelFontMetrics.Get("Calibri", 11, false, false), Is.Not.SameAs(ExcelFontMetrics.Get("Calibri", 11.5, false, false)));
        }

        [Test]
        public void PixelsToColumnWidthTest()
        {
            // Excel's default column is 64 pixels, which it stores as 9.140625 characters of Calibri 11
            Assert.That(ExcelFontMetrics.PixelsToColumnWidth(64, Calibri11), Is.EqualTo(9.140625));

            // Rounded down to 1/256 of a character
            Assert.That(ExcelFontMetrics.PixelsToColumnWidth(1, Calibri11), Is.EqualTo(36 / 256.0));
            Assert.That(ExcelFontMetrics.PixelsToColumnWidth(0, Calibri11), Is.EqualTo(0));
            Assert.That(ExcelFontMetrics.PixelsToColumnWidth(-5, Calibri11), Is.EqualTo(0));

            // In characters of the default font, so a wider font gives fewer characters
            Assert.That(ExcelFontMetrics.PixelsToColumnWidth(110, ExcelFontMetrics.Get("Verdana", 12, true, false)), Is.EqualTo(10));
        }
    }
}
