/*
 * Copyright (C) 2004-2026 AMain.com, Inc.
 * All Rights Reserved
 *
 * See LICENSE.txt for details or visit http://www.opensource.org/licenses/ms-pl.html for MS-PL and http://opensource.org/licenses/Apache-2.0 for Apache 2.0.
 */

using System;
using System.IO;
using System.Linq;
using ExcelHelper.TextMeasurement;
using NUnit.Framework;

namespace ExcelHelper.Tests.TextMeasurement
{
    [TestFixture]
    public class FontWidthTableTests
    {
        private static readonly string[] ExpectedFaces = {
            "Arial", "Arial Narrow", "Calibri", "Calibri Light", "Cambria", "Consolas", "Courier New", "Georgia",
            "Segoe UI", "Tahoma", "Times New Roman", "Verdana",
        };

        [Test]
        public void DefaultTableTest()
        {
            var table = FontWidthTable.Default;
            Assert.That(table.FaceNames, Is.EquivalentTo(ExpectedFaces));
            Assert.That(table.Characters, Is.EqualTo(FontWidthTable.StandardCharacters()));
            Assert.That(table.MinPixelHeight, Is.EqualTo(8));
            Assert.That(table.MaxPixelHeight, Is.EqualTo(48));
            foreach (var name in ExpectedFaces) {
                foreach (var bold in new[] { false, true }) {
                    foreach (var italic in new[] { false, true }) {
                        var face = table.Find(name, bold, italic);
                        Assert.That(face, Is.Not.Null, $"{name} bold {bold} italic {italic}");
                        Assert.That(face.Name, Is.EqualTo(name));
                        Assert.That(face.Bold, Is.EqualTo(bold));
                        Assert.That(face.Italic, Is.EqualTo(italic));
                        Assert.That(face.LineHeight, Is.InRange(1.0f, 1.5f));
                    }
                }
            }
        }

        [Test]
        public void DefaultTableValuesTest()
        {
            // A few GDI widths for Calibri 11, which is 15 pixels high
            var table = FontWidthTable.Default;
            var calibri = table.Find("Calibri", false, false);
            Assert.That(calibri.GetWidth(15, table.IndexOf('0')), Is.EqualTo(7));
            Assert.That(calibri.GetWidth(15, table.IndexOf('W')), Is.EqualTo(13));
            Assert.That(calibri.GetWidth(15, table.IndexOf('i')), Is.EqualTo(4));
            Assert.That(calibri.GetCellHeight(15), Is.EqualTo(18));

            // Widths grow with the size
            Assert.That(calibri.GetWidth(48, table.IndexOf('W')), Is.GreaterThan(calibri.GetWidth(8, table.IndexOf('W'))));
        }

        [Test]
        public void StandardCharactersTest()
        {
            var characters = FontWidthTable.StandardCharacters();
            Assert.That(characters, Is.Unique);
            Assert.That(characters, Does.Contain('A').And.Contain(' ').And.Contain('~').And.Contain('é').And.Contain('ſ'));
            Assert.That(characters, Does.Contain('Ω').And.Contain('Ж').And.Contain('€').And.Contain('—').And.Contain('™'));
            Assert.That(characters, Does.Contain('\t').And.Contain('\n').And.Contain('\r'));
            Assert.That(characters, Does.Not.Contain('\u0001').And.Not.Contain('\u007F').And.Not.Contain('\u0080').And.Not.Contain('΢'));
        }

        [Test]
        public void IndexOfTest()
        {
            var table = FontWidthTable.Default;
            var characters = FontWidthTable.StandardCharacters();
            Assert.That(table.IndexOf(' '), Is.EqualTo(0));
            Assert.That(table.IndexOf('A'), Is.EqualTo('A' - ' '));
            Assert.That(table.IndexOf('Ж'), Is.EqualTo(Array.IndexOf(characters, 'Ж')));
            Assert.That(table.IndexOf('€'), Is.EqualTo(Array.IndexOf(characters, '€')));
            Assert.That(table.IndexOf('\n'), Is.EqualTo(Array.IndexOf(characters, '\n')).And.GreaterThan(0));
            Assert.That(table.IndexOf('\u0001'), Is.EqualTo(-1));
            Assert.That(table.IndexOf('ӿ'), Is.EqualTo(-1));
            Assert.That(table.IndexOf('日'), Is.EqualTo(-1));
            Assert.That(table.IndexOf('￿'), Is.EqualTo(-1));
        }

        [Test]
        public void FindTest()
        {
            var table = FontWidthTable.Default;
            Assert.That(table.Find("calibri", false, false), Is.SameAs(table.Find("Calibri", false, false)));
            Assert.That(table.Find(" Calibri ", false, false), Is.SameAs(table.Find("Calibri", false, false)));
            Assert.That(table.Find("Calibri", true, true), Is.Not.SameAs(table.Find("Calibri", false, false)));
            Assert.That(table.Find("Comic Sans MS", false, false), Is.Null);
            Assert.That(table.Find(null, false, false), Is.Null);
        }

        [Test]
        public void RoundTripTest()
        {
            // Widths that shrink as the size grows wrap around when stored as differences
            var characters = new[] { 'a', 'Ж', '€' };
            var faces = new[] { "One", "Two" }.SelectMany(name => Enumerable.Range(0, FontWidthTable.StyleCount).Select(style =>
                new FontFaceWidths(name, (style & 1) != 0, (style & 2) != 0, 1.25f + style, 10,
                    new byte[] { 12, 13, (byte)(14 + style) },
                    new[] {
                        new byte[] { 5, 255, 0 },
                        new byte[] { 6, 0, 200 },
                        new byte[] { (byte)(7 + style), 1, 3 },
                    }))).ToList();
            var table = new FontWidthTable(characters, 10, 12, faces);

            var stream = new MemoryStream();
            table.Write(stream);
            stream.Position = 0;
            var copy = FontWidthTable.Read(stream);

            Assert.That(copy.Characters, Is.EqualTo(characters));
            Assert.That(copy.MinPixelHeight, Is.EqualTo(10));
            Assert.That(copy.MaxPixelHeight, Is.EqualTo(12));
            Assert.That(copy.FaceNames, Is.EquivalentTo(new[] { "One", "Two" }));
            foreach (var face in faces) {
                var other = copy.Find(face.Name, face.Bold, face.Italic);
                Assert.That(other.LineHeight, Is.EqualTo(face.LineHeight));
                for (var px = 10; px <= 12; px++) {
                    Assert.That(other.GetCellHeight(px), Is.EqualTo(face.GetCellHeight(px)));
                    for (var i = 0; i < characters.Length; i++) {
                        Assert.That(other.GetWidth(px, i), Is.EqualTo(face.GetWidth(px, i)), $"{face.Name} {px} px {characters[i]}");
                    }
                }
            }
        }

        [Test]
        public void WriteNeedsEveryStyleTest()
        {
            var face = new FontFaceWidths("One", false, false, 1.2f, 10, new byte[] { 12 }, new[] { new byte[] { 5 } });
            var table = new FontWidthTable(new[] { 'a' }, 10, 10, new[] { face });
            Assert.Throws<InvalidOperationException>(() => table.Write(new MemoryStream()));
        }

        [Test]
        public void ReadBadDataTest()
        {
            Assert.Throws<InvalidDataException>(() => FontWidthTable.Read(new MemoryStream(new byte[] { 1, 2, 3, 4, 5 })));
            Assert.Throws<InvalidDataException>(() => FontWidthTable.Read(new MemoryStream(new byte[] { (byte)'X', (byte)'L' })));

            var stream = new MemoryStream();
            SmallTable().Write(stream);
            var data = Decompress(stream.ToArray());
            Assert.DoesNotThrow(() => FontWidthTable.Read(new MemoryStream(Compress(data))));

            // Right magic number, but the wrong version
            var wrongVersion = data.ToArray();
            wrongVersion[0] = 99;
            Assert.Throws<InvalidDataException>(() => FontWidthTable.Read(new MemoryStream(Compress(wrongVersion))));

            // Cut short
            var truncated = data.Take(data.Length - 3).ToArray();
            Assert.Throws<EndOfStreamException>(() => FontWidthTable.Read(new MemoryStream(Compress(truncated))));
        }

        [Test]
        public void ConstructorChecksTest()
        {
            var face = new FontFaceWidths("One", false, false, 1.2f, 10, new byte[] { 12, 13 }, new[] { new byte[] { 5 }, new byte[] { 6 } });
            Assert.Throws<ArgumentNullException>(() => new FontWidthTable(null, 10, 11, new[] { face }));
            Assert.Throws<ArgumentOutOfRangeException>(() => new FontWidthTable(new[] { 'a' }, 0, 11, new[] { face }));
            Assert.Throws<ArgumentOutOfRangeException>(() => new FontWidthTable(new[] { 'a' }, 12, 11, new[] { face }));
            Assert.Throws<ArgumentOutOfRangeException>(() => new FontWidthTable(new[] { 'a' }, 10, 256, new[] { face }));
            Assert.Throws<ArgumentException>(() => new FontWidthTable(new[] { 'a' }, 10, 12, new[] { face }), "wrong size count");
            Assert.Throws<ArgumentException>(() => new FontWidthTable(new[] { 'a' }, 9, 10, new[] { face }), "wrong first size");
            Assert.Throws<ArgumentException>(() => new FontWidthTable(new[] { 'a', 'b' }, 10, 11, new[] { face }), "wrong character count");
            Assert.DoesNotThrow(() => new FontWidthTable(new[] { 'a' }, 10, 11, new[] { face }));

            Assert.Throws<ArgumentNullException>(() => new FontFaceWidths(null, false, false, 1, 10, new byte[1], new[] { new byte[1] }));
            Assert.Throws<ArgumentNullException>(() => new FontFaceWidths("x", false, false, 1, 10, null, new[] { new byte[1] }));
            Assert.Throws<ArgumentNullException>(() => new FontFaceWidths("x", false, false, 1, 10, new byte[1], null));
            Assert.Throws<ArgumentException>(() => new FontFaceWidths("x", false, false, 1, 10, new byte[2], new[] { new byte[1] }));
            Assert.Throws<ArgumentException>(() => new FontFaceWidths("x", false, false, 1, 10, new byte[0], new byte[0][]));
            Assert.Throws<ArgumentException>(() => new FontFaceWidths("x", false, false, 1, 10, new byte[2], new[] { new byte[1], new byte[2] }));
        }

        private static byte[] Decompress(
            byte[] table)
        {
            using (var deflate = new System.IO.Compression.DeflateStream(new MemoryStream(table, 4, table.Length - 4),
                System.IO.Compression.CompressionMode.Decompress))
            using (var output = new MemoryStream()) {
                deflate.CopyTo(output);
                return output.ToArray();
            }
        }

        private static byte[] Compress(
            byte[] data)
        {
            var output = new MemoryStream();
            output.Write(new[] { (byte)'X', (byte)'L', (byte)'F', (byte)'W' }, 0, 4);
            using (var deflate = new System.IO.Compression.DeflateStream(output, System.IO.Compression.CompressionLevel.Optimal, true)) {
                deflate.Write(data, 0, data.Length);
            }
            return output.ToArray();
        }

        private static FontWidthTable SmallTable()
        {
            var faces = Enumerable.Range(0, FontWidthTable.StyleCount).Select(style =>
                new FontFaceWidths("One", (style & 1) != 0, (style & 2) != 0, 1.2f, 10, new byte[] { 12 }, new[] { new byte[] { 5, 6 } }));
            return new FontWidthTable(new[] { 'a', 'b' }, 10, 10, faces);
        }
    }
}
