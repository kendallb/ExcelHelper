/*
 * Copyright (C) 2004-2026 AMain.com, Inc.
 * All Rights Reserved
 *
 * See LICENSE.txt for details or visit http://www.opensource.org/licenses/ms-pl.html for MS-PL and http://opensource.org/licenses/Apache-2.0 for Apache 2.0.
 */

using System.Collections.Generic;
using System.Linq;
using ExcelHelper.TextMeasurement;
using NUnit.Framework;

namespace ExcelHelper.Tests.TextMeasurement
{
    /// <summary>
    /// Checks the built in font width table against GDI on Windows. If these fail after a Windows update changed a
    /// font, regenerate the table with the FontWidthGenerator project.
    /// </summary>
    [TestFixture]
    [Platform("Win")]
    public class FontWidthTableGdiTests
    {
        private static IEnumerable<string> Faces => FontWidthTable.Default.FaceNames.OrderBy(name => name);

        // Measuring every size takes about 20 seconds, so check the smallest and largest and the common sizes:
        // 6, 9, 10, 11, 12, 15, 20, 28 and 36 points
        private static readonly int[] PixelHeights = { 8, 12, 13, 15, 16, 20, 27, 37, 48 };

        [Test]
        public void PixelHeightsInTableTest()
        {
            Assert.That(PixelHeights.Min(), Is.EqualTo(FontWidthTable.Default.MinPixelHeight));
            Assert.That(PixelHeights.Max(), Is.EqualTo(FontWidthTable.Default.MaxPixelHeight));
        }

        [TestCaseSource(nameof(Faces))]
        public void TableMatchesGdiTest(
            string name)
        {
            var table = FontWidthTable.Default;
            var mismatches = new List<string>();
            foreach (var bold in new[] { false, true }) {
                foreach (var italic in new[] { false, true }) {
                    var face = table.Find(name, bold, italic);
                    foreach (var px in PixelHeights) {
                        using (var gdi = new GdiText(name, px, bold, italic)) {
                            if (!gdi.IsInstalled) {
                                Assert.Ignore($"{name} is not installed");
                            }
                            for (var i = 0; i < table.Characters.Count; i++) {
                                var c = table.Characters[i];
                                var expected = gdi.Measure(c.ToString());
                                if (face.GetWidth(px, i) != expected && mismatches.Count < 20) {
                                    mismatches.Add($"bold {bold} italic {italic} {px} px U+{(int)c:X4}: table {face.GetWidth(px, i)}, GDI {expected}");
                                }
                            }
                        }
                    }
                }
            }
            Assert.That(mismatches, Is.Empty);
        }

        [TestCase("Calibri", 15, false, false)]
        [TestCase("Calibri", 15, true, false)]
        [TestCase("Arial", 13, false, false)]
        [TestCase("Times New Roman", 19, false, true)]
        [TestCase("Verdana", 16, true, false)]
        public void GdiDoesNotKernTest(
            string name,
            int px,
            bool bold,
            bool italic)
        {
            // The table relies on GDI measuring a string as the sum of its characters, even for pairs that other
            // text engines kern, like AV, To and Wa
            var font = new ExcelFontMetrics(FontWidthTable.Default, name, px * 72 / 96.0, bold, italic);
            using (var gdi = new GdiText(name, px, bold, italic)) {
                if (!gdi.IsInstalled) {
                    Assert.Ignore($"{name} is not installed");
                }
                foreach (var text in new[] { "AVATAR Toyota", "Wave To Yellow", "LT-Avery 7/11", "Ünïcödé Ñame", "Привет мир" }) {
                    Assert.That(font.MeasureText(text), Is.EqualTo(gdi.Measure(text)), text);
                }
            }
        }
    }
}
