/*
 * Copyright (C) 2004-2026 AMain.com, Inc.
 * All Rights Reserved
 *
 * See LICENSE.txt for details or visit http://www.opensource.org/licenses/ms-pl.html for MS-PL and http://opensource.org/licenses/Apache-2.0 for Apache 2.0.
 */

using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;

namespace ExcelHelper.TextMeasurement
{
    /// <summary>
    /// Table of character widths in pixels at 96 DPI, as Windows GDI measures them, for a set of common fonts in
    /// each style and pixel size. Excel sizes columns from GDI widths, and GDI does not kern, so the width of a
    /// string is the sum of the widths of its characters. That lets us size columns the way Excel does on any
    /// operating system, without the fonts being installed. The table is generated on Windows by the
    /// FontWidthGenerator project and embedded in the assembly.
    /// </summary>
    internal sealed class FontWidthTable
    {
        /// <summary>
        /// Name of the embedded resource holding the default table
        /// </summary>
        public const string ResourceName = "ExcelHelper.TextMeasurement.FontWidths.bin";

        /// <summary>
        /// Version of the file format, which starts after the four byte magic number
        /// </summary>
        public const byte FormatVersion = 1;

        /// <summary>
        /// Number of styles stored for each face: regular, bold, italic and bold italic
        /// </summary>
        public const int StyleCount = 4;

        // Characters below this are looked up in an array, the rest in a dictionary
        private const int LowLimit = 0x500;

        private static readonly byte[] Magic = { (byte)'X', (byte)'L', (byte)'F', (byte)'W' };
        private static readonly Lazy<FontWidthTable> DefaultTable = new Lazy<FontWidthTable>(LoadDefault);

        private readonly char[] _characters;
        private readonly short[] _lowIndex = new short[LowLimit];
        private readonly Dictionary<char, int> _highIndex = new Dictionary<char, int>();
        private readonly Dictionary<string, FontFaceWidths[]> _faces = new Dictionary<string, FontFaceWidths[]>(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// Creates a table from measured data
        /// </summary>
        /// <param name="characters">The characters in the table, in the order of the widths for each face</param>
        /// <param name="minPixelHeight">Smallest font height in pixels in the table</param>
        /// <param name="maxPixelHeight">Largest font height in pixels in the table</param>
        /// <param name="faces">Widths for each face and style</param>
        public FontWidthTable(
            char[] characters,
            int minPixelHeight,
            int maxPixelHeight,
            IEnumerable<FontFaceWidths> faces)
        {
            if (minPixelHeight < 1 || maxPixelHeight < minPixelHeight || maxPixelHeight > byte.MaxValue) {
                throw new ArgumentOutOfRangeException(nameof(maxPixelHeight));
            }
            _characters = characters ?? throw new ArgumentNullException(nameof(characters));
            MinPixelHeight = minPixelHeight;
            MaxPixelHeight = maxPixelHeight;
            for (var i = 0; i < _lowIndex.Length; i++) {
                _lowIndex[i] = -1;
            }
            for (var i = 0; i < characters.Length; i++) {
                var c = characters[i];
                if (c < LowLimit) {
                    _lowIndex[c] = (short)i;
                } else {
                    _highIndex[c] = i;
                }
            }
            foreach (var face in faces) {
                if (face.MinPixelHeight != minPixelHeight || face.SizeCount != maxPixelHeight - minPixelHeight + 1 ||
                    face.CharacterCount != characters.Length) {
                    throw new ArgumentException($"Widths for {face.Name} do not match the table size.", nameof(faces));
                }
                if (!_faces.TryGetValue(face.Name, out var styles)) {
                    styles = new FontFaceWidths[StyleCount];
                    _faces.Add(face.Name, styles);
                }
                styles[StyleIndex(face.Bold, face.Italic)] = face;
            }
        }

        /// <summary>
        /// Gets the default table embedded in the assembly
        /// </summary>
        public static FontWidthTable Default => DefaultTable.Value;

        /// <summary>
        /// Gets the characters in the table
        /// </summary>
        public IReadOnlyList<char> Characters => _characters;

        /// <summary>
        /// Gets the smallest font height in pixels in the table
        /// </summary>
        public int MinPixelHeight { get; }

        /// <summary>
        /// Gets the largest font height in pixels in the table
        /// </summary>
        public int MaxPixelHeight { get; }

        /// <summary>
        /// Gets the names of the faces in the table
        /// </summary>
        public IEnumerable<string> FaceNames => _faces.Keys;

        /// <summary>
        /// Finds the widths for a face and style
        /// </summary>
        /// <param name="name">Face name, matched without regard to case</param>
        /// <param name="bold">True for the bold style</param>
        /// <param name="italic">True for the italic style</param>
        /// <returns>The widths, or null if the face is not in the table</returns>
        public FontFaceWidths Find(
            string name,
            bool bold,
            bool italic)
        {
            if (name == null || !_faces.TryGetValue(name.Trim(), out var styles)) {
                return null;
            }
            return styles[StyleIndex(bold, italic)];
        }

        /// <summary>
        /// Gets the index of a character in the table
        /// </summary>
        /// <param name="c">Character to find</param>
        /// <returns>Index of the character, or -1 if it is not in the table</returns>
        public int IndexOf(
            char c)
        {
            if (c < LowLimit) {
                return _lowIndex[c];
            }
            return _highIndex.TryGetValue(c, out var index) ? index : -1;
        }

        /// <summary>
        /// The characters the generator measures: Basic Latin, Latin-1, Latin Extended-A, Greek, Cyrillic and the
        /// punctuation and symbols in Windows code page 1252, plus tab, line feed and carriage return.
        /// </summary>
        public static char[] StandardCharacters()
        {
            var list = new List<char>();
            AddRange(list, 0x20, 0x7E);
            AddRange(list, 0xA0, 0x17F);
            list.AddRange(new[] { 'ƒ', 'ˆ', '˜' });
            AddRange(list, 0x391, 0x3A1);
            AddRange(list, 0x3A3, 0x3A9);
            AddRange(list, 0x3B1, 0x3C9);
            AddRange(list, 0x400, 0x45F);
            list.AddRange(new[] {
                '–', '—', '‘', '’', '‚', '“', '”', '„', '†', '‡',
                '•', '…', '‰', '‹', '›', '€', '™',
            });

            // The only control characters a cell can hold. Excel shows them on one line as boxes unless the cell wraps.
            list.AddRange(new[] { '\t', '\n', '\r' });
            return list.ToArray();
        }

        private static void AddRange(
            List<char> list,
            int first,
            int last)
        {
            for (var c = first; c <= last; c++) {
                list.Add((char)c);
            }
        }

        private static int StyleIndex(
            bool bold,
            bool italic)
        {
            return (bold ? 1 : 0) | (italic ? 2 : 0);
        }

        private static FontWidthTable LoadDefault()
        {
            var assembly = typeof(FontWidthTable).Assembly;
            using (var stream = assembly.GetManifestResourceStream(ResourceName)) {
                if (stream == null) {
                    throw new InvalidOperationException($"The font width table resource {ResourceName} is missing.");
                }
                return Read(stream);
            }
        }

        /// <summary>
        /// Reads a table written by <see cref="Write"/>
        /// </summary>
        /// <param name="stream">Stream to read from</param>
        /// <returns>The table</returns>
        public static FontWidthTable Read(
            Stream stream)
        {
            var magic = new byte[Magic.Length];
            if (stream.Read(magic, 0, magic.Length) != magic.Length || !magic.SequenceEqual(Magic)) {
                throw new InvalidDataException("Not a font width table.");
            }
            using (var deflate = new DeflateStream(stream, CompressionMode.Decompress, true))
            using (var reader = new BinaryReader(deflate)) {
                var version = reader.ReadByte();
                if (version != FormatVersion) {
                    throw new InvalidDataException($"Unsupported font width table version {version}.");
                }
                var characters = new char[reader.ReadUInt16()];
                for (var i = 0; i < characters.Length; i++) {
                    characters[i] = (char)reader.ReadUInt16();
                }
                int minPixelHeight = reader.ReadByte();
                int maxPixelHeight = reader.ReadByte();
                var sizeCount = maxPixelHeight - minPixelHeight + 1;
                var faceCount = reader.ReadByte();
                var faces = new List<FontFaceWidths>();
                for (var f = 0; f < faceCount; f++) {
                    var name = reader.ReadString();
                    for (var s = 0; s < StyleCount; s++) {
                        var lineHeight = reader.ReadSingle();
                        var cellHeights = reader.ReadBytes(sizeCount);
                        if (cellHeights.Length != sizeCount) {
                            throw new EndOfStreamException();
                        }
                        var widths = new byte[sizeCount][];
                        for (var size = 0; size < sizeCount; size++) {
                            widths[size] = new byte[characters.Length];
                        }

                        // Each character's widths are stored together, smallest size first, as the difference from
                        // the size below, which compresses well
                        for (var i = 0; i < characters.Length; i++) {
                            var deltas = reader.ReadBytes(sizeCount);
                            if (deltas.Length != sizeCount) {
                                throw new EndOfStreamException();
                            }
                            byte width = 0;
                            for (var size = 0; size < sizeCount; size++) {
                                width = unchecked((byte)(width + deltas[size]));
                                widths[size][i] = width;
                            }
                        }
                        faces.Add(new FontFaceWidths(name, (s & 1) != 0, (s & 2) != 0, lineHeight, minPixelHeight, cellHeights, widths));
                    }
                }
                return new FontWidthTable(characters, minPixelHeight, maxPixelHeight, faces);
            }
        }

        /// <summary>
        /// Writes the table in the compressed form <see cref="Read"/> expects. Every face must have all four styles.
        /// </summary>
        /// <param name="stream">Stream to write to</param>
        public void Write(
            Stream stream)
        {
            stream.Write(Magic, 0, Magic.Length);
            using (var deflate = new DeflateStream(stream, CompressionLevel.Optimal, true))
            using (var writer = new BinaryWriter(deflate)) {
                writer.Write(FormatVersion);
                writer.Write((ushort)_characters.Length);
                foreach (var c in _characters) {
                    writer.Write((ushort)c);
                }
                writer.Write((byte)MinPixelHeight);
                writer.Write((byte)MaxPixelHeight);
                writer.Write((byte)_faces.Count);
                foreach (var pair in _faces.OrderBy(p => p.Key, StringComparer.OrdinalIgnoreCase)) {
                    writer.Write(pair.Key);
                    foreach (var face in pair.Value) {
                        if (face == null) {
                            throw new InvalidOperationException($"{pair.Key} is missing a style.");
                        }
                        writer.Write(face.LineHeight);
                        for (var px = MinPixelHeight; px <= MaxPixelHeight; px++) {
                            writer.Write((byte)face.GetCellHeight(px));
                        }
                        for (var i = 0; i < _characters.Length; i++) {
                            for (var px = MinPixelHeight; px <= MaxPixelHeight; px++) {
                                var width = face.GetWidth(px, i);
                                var below = px > MinPixelHeight ? face.GetWidth(px - 1, i) : 0;
                                writer.Write(unchecked((byte)(width - below)));
                            }
                        }
                    }
                }
            }
        }
    }
}
