/*
 * Copyright (C) 2004-2017 AMain.com, Inc.
 * Copyright 2009-2013 Josh Close
 * All Rights Reserved
 * 
 * See LICENSE.txt for details or visit http://www.opensource.org/licenses/ms-pl.html for MS-PL and http://opensource.org/licenses/Apache-2.0 for Apache 2.0.
 */

using System;

namespace ExcelHelper.TypeConversion
{
    /// <summary>
    /// Converts a TimeSpan to and from an Excel value.
    /// </summary>
    public class TimeSpanConverter : DefaultTypeConverter
    {
        /// <summary>
        /// Constructor for the type converter
        /// </summary>
        public TimeSpanConverter()
            : base(false, typeof(TimeSpan))
        {
        }

        /// <summary>
        /// Rounds a time span read from Excel to the nearest millisecond, with halves rounded away from zero.
        /// Excel stores time spans as fractional days. .NET Framework rounds those to the nearest millisecond,
        /// but .NET Core 3.0 and later keep the full precision of the double, so 4.005 seconds comes back as
        /// 4.0049999. Rounding here makes every runtime give the same value.
        /// </summary>
        /// <param name="value">The time span to round.</param>
        /// <returns>The rounded time span.</returns>
        /// <exception cref="OverflowException">The rounded value is outside the range of <see cref="TimeSpan"/>.</exception>
        internal static TimeSpan RoundToMilliseconds(
            TimeSpan value)
        {
            var ticks = value.Ticks;
            var remainder = ticks % TimeSpan.TicksPerMillisecond;
            ticks -= remainder;
            checked {
                if (remainder >= TimeSpan.TicksPerMillisecond / 2) {
                    ticks += TimeSpan.TicksPerMillisecond;
                } else if (remainder <= -TimeSpan.TicksPerMillisecond / 2) {
                    ticks -= TimeSpan.TicksPerMillisecond;
                }
            }
            return new TimeSpan(ticks);
        }

        /// <summary>
        /// Converts an Excel value to an object.
        /// </summary>
        /// <param name="options">The options to use when converting.</param>
        /// <param name="excelValue">The Excel value to convert to an object.</param>
        /// <returns>The object created from the Excel value.</returns>
        public override object ConvertFromExcel(
            TypeConverterOptions options,
            object excelValue)
        {
            if (excelValue != null) {
                // ClosedXML can store time spans natively in Excel
                var type = excelValue.GetType();
                if (type == typeof(TimeSpan)) {
                    return RoundToMilliseconds((TimeSpan)excelValue);
                } else if (type == typeof(DateTime)) {
                    // ExcelDataReader reads TimeSpans as DateTime values
                    var dt = (DateTime)excelValue;
                    return new TimeSpan(dt.DayOfYear, dt.Hour, dt.Minute, dt.Second, dt.Millisecond);
                }

                // Try to parse the timespan as a string if it comes in that way
                if (excelValue is string text) {
                    var formatProvider = (IFormatProvider)options.CultureInfo;
                    if (TimeSpan.TryParse(text, formatProvider, out var span)) {
                        return span;
                    }
                }
            }

            // Fail if we cannot parse the value
            return base.ConvertFromExcel(options, excelValue);
        }
    }
}