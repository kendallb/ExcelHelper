/*
 * Copyright (C) 2004-2026 AMain.com, Inc.
 * All Rights Reserved
 *
 * See LICENSE.txt for details or visit http://www.opensource.org/licenses/ms-pl.html for MS-PL and http://opensource.org/licenses/Apache-2.0 for Apache 2.0.
 */

using System;

namespace ExcelHelper.TextMeasurement
{
    /// <summary>
    /// GDI character widths for one face and style, at each pixel size in a <see cref="FontWidthTable"/>
    /// </summary>
    internal sealed class FontFaceWidths
    {
        private readonly byte[] _cellHeights;
        private readonly byte[][] _widths;

        /// <summary>
        /// Creates the widths for a face and style
        /// </summary>
        /// <param name="name">Face name</param>
        /// <param name="bold">True for the bold style</param>
        /// <param name="italic">True for the italic style</param>
        /// <param name="lineHeight">Height of a line of text as a fraction of the em height</param>
        /// <param name="minPixelHeight">Font height in pixels of the first size</param>
        /// <param name="cellHeights">GDI cell height (tmHeight) in pixels for each size, smallest first</param>
        /// <param name="widths">Character widths in pixels for each size, smallest first</param>
        public FontFaceWidths(
            string name,
            bool bold,
            bool italic,
            float lineHeight,
            int minPixelHeight,
            byte[] cellHeights,
            byte[][] widths)
        {
            Name = name ?? throw new ArgumentNullException(nameof(name));
            Bold = bold;
            Italic = italic;
            LineHeight = lineHeight;
            MinPixelHeight = minPixelHeight;
            _cellHeights = cellHeights ?? throw new ArgumentNullException(nameof(cellHeights));
            _widths = widths ?? throw new ArgumentNullException(nameof(widths));
            if (cellHeights.Length != widths.Length || widths.Length == 0) {
                throw new ArgumentException("There must be one cell height for each size.", nameof(cellHeights));
            }
            CharacterCount = widths[0].Length;
            foreach (var row in widths) {
                if (row == null || row.Length != CharacterCount) {
                    throw new ArgumentException("Every size must have a width for each character.", nameof(widths));
                }
            }
        }

        /// <summary>
        /// Gets the face name
        /// </summary>
        public string Name { get; }

        /// <summary>
        /// Gets a value indicating if these are the bold widths
        /// </summary>
        public bool Bold { get; }

        /// <summary>
        /// Gets a value indicating if these are the italic widths
        /// </summary>
        public bool Italic { get; }

        /// <summary>
        /// Gets the height of a line of text as a fraction of the em height, as System.Drawing measures it: the cell
        /// ascent plus descent, without the line gap
        /// </summary>
        public float LineHeight { get; }

        /// <summary>
        /// Gets the number of sizes
        /// </summary>
        public int SizeCount => _widths.Length;

        /// <summary>
        /// Gets the number of characters at each size
        /// </summary>
        public int CharacterCount { get; }

        /// <summary>
        /// Gets the smallest font height in pixels, which the first entry of each array is for
        /// </summary>
        public int MinPixelHeight { get; }

        /// <summary>
        /// Gets the width of a character
        /// </summary>
        /// <param name="pixelHeight">Font height in pixels, which must be in the table</param>
        /// <param name="index">Index of the character in the table</param>
        /// <returns>Width in pixels</returns>
        public int GetWidth(
            int pixelHeight,
            int index)
        {
            return _widths[pixelHeight - MinPixelHeight][index];
        }

        /// <summary>
        /// Gets the GDI cell height (tmHeight)
        /// </summary>
        /// <param name="pixelHeight">Font height in pixels, which must be in the table</param>
        /// <returns>Cell height in pixels</returns>
        public int GetCellHeight(
            int pixelHeight)
        {
            return _cellHeights[pixelHeight - MinPixelHeight];
        }
    }
}
