/*
 * Copyright (C) 2004-2017 AMain.com, Inc.
 * Copyright 2009-2013 Josh Close
 * All Rights Reserved
 *
 * See LICENSE.txt for details or visit http://www.opensource.org/licenses/ms-pl.html for MS-PL and http://opensource.org/licenses/Apache-2.0 for Apache 2.0.
 */

using System;
using System.Globalization;
using ExcelHelper.TypeConversion;
using NUnit.Framework;
using NUnit.Framework.Legacy;

namespace ExcelHelper.Tests.TypeConversion
{
    [TestFixture]
    public class TimeSpanConverterTests
    {
        [Test]
        public void PropertiesTest()
        {
            var converter = new TimeSpanConverter();
            ClassicAssert.AreEqual(false, converter.AcceptsNativeType);
            ClassicAssert.AreEqual(typeof(TimeSpan), converter.ConvertedType);
        }

        [Test]
        public void ConvertFromExcelRoundsTimeSpanToMillisecondsTest()
        {
            var converter = new TimeSpanConverter();
            var typeConverterOptions = new TypeConverterOptions {
                CultureInfo = CultureInfo.CurrentCulture
            };
            var baseTicks = new TimeSpan(45, 2, 3, 4, 5).Ticks;

            // Below the midpoint rounds down, the midpoint and above round up
            ClassicAssert.AreEqual(new TimeSpan(baseTicks), converter.ConvertFromExcel(typeConverterOptions, new TimeSpan(baseTicks - 1)));
            ClassicAssert.AreEqual(new TimeSpan(baseTicks), converter.ConvertFromExcel(typeConverterOptions, new TimeSpan(baseTicks + 4999)));
            ClassicAssert.AreEqual(new TimeSpan(baseTicks + 10000), converter.ConvertFromExcel(typeConverterOptions, new TimeSpan(baseTicks + 5000)));
            ClassicAssert.AreEqual(new TimeSpan(baseTicks), converter.ConvertFromExcel(typeConverterOptions, new TimeSpan(baseTicks)));

            // Negative spans round away from zero at the midpoint too
            ClassicAssert.AreEqual(new TimeSpan(-baseTicks), converter.ConvertFromExcel(typeConverterOptions, new TimeSpan(-baseTicks - 4999)));
            ClassicAssert.AreEqual(new TimeSpan(-baseTicks - 10000), converter.ConvertFromExcel(typeConverterOptions, new TimeSpan(-baseTicks - 5000)));

            // Rounding past the end of the TimeSpan range throws rather than wrapping around
            Assert.Throws<OverflowException>(() => converter.ConvertFromExcel(typeConverterOptions, TimeSpan.MaxValue));
            Assert.Throws<OverflowException>(() => converter.ConvertFromExcel(typeConverterOptions, TimeSpan.MinValue));
        }

        [Test]
        public void ConvertToExcelTest()
        {
            var converter = new TimeSpanConverter();
            var typeConverterOptions = new TypeConverterOptions {
                CultureInfo = CultureInfo.CurrentCulture
            };

            var dateTime = DateTime.Now;
            var timeSpan = new TimeSpan(dateTime.Hour, dateTime.Minute, dateTime.Second, dateTime.Millisecond);

            // Valid conversions.
            ClassicAssert.AreEqual(timeSpan.ToString(), converter.ConvertToExcel(typeConverterOptions, timeSpan));

            // Invalid conversions.
            ClassicAssert.AreEqual("1", converter.ConvertToExcel(typeConverterOptions, 1));
            ClassicAssert.AreEqual(null, converter.ConvertToExcel(typeConverterOptions, null));
        }

        [Test]
        public void ConvertFromExcelTest()
        {
            var converter = new TimeSpanConverter();
            var typeConverterOptions = new TypeConverterOptions {
                CultureInfo = CultureInfo.CurrentCulture
            };

            var dateTime = DateTime.Now;
            var timeSpan = new TimeSpan(dateTime.Hour, dateTime.Minute, dateTime.Second, dateTime.Millisecond);
            var timeString = timeSpan.ToString();

            // Valid conversions.
            ClassicAssert.AreEqual(timeString, converter.ConvertFromExcel(typeConverterOptions, timeSpan.ToString()).ToString());
            ClassicAssert.AreEqual(timeString, converter.ConvertFromExcel(typeConverterOptions, " " + timeSpan + " ").ToString());

            // Invalid conversions.
            try {
                converter.ConvertFromExcel(typeConverterOptions, null);
                Assert.Fail();
            } catch (ExcelTypeConverterException) {
            }
        }

        [Test]
        public void ComponentModelCompatibilityTest()
        {
            var converter = new TimeSpanConverter();
            var cmConverter = new System.ComponentModel.TimeSpanConverter();

            var typeConverterOptions = new TypeConverterOptions {
                CultureInfo = CultureInfo.CurrentCulture
            };

            try {
                cmConverter.ConvertFromString("");
                Assert.Fail();
            } catch (FormatException) {
            }

            try {
                converter.ConvertFromExcel(typeConverterOptions, "");
                Assert.Fail();
            } catch (ExcelTypeConverterException) {
            }

            try {
                cmConverter.ConvertFromString(null);
                Assert.Fail();
            } catch (NotSupportedException) {
            }

            try {
                converter.ConvertFromExcel(typeConverterOptions, null);
                Assert.Fail();
            } catch (ExcelTypeConverterException) {
            }
        }
    }
}
