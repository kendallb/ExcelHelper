/*
 * Copyright (C) 2004-2026 AMain.com, Inc.
 * All Rights Reserved
 *
 * See LICENSE.txt for details or visit http://www.opensource.org/licenses/ms-pl.html for MS-PL and http://opensource.org/licenses/Apache-2.0 for Apache 2.0.
 */

using C1.Excel;

namespace ExcelHelper
{
    /// <summary>
    /// Creates C1 workbooks. C1 checks its license when the first workbook in a process is created, and that
    /// first check is not safe to make from several threads at once: some of them fail with "The ComponentOne
    /// license key is invalid or missing" or an exception from a collection. So workbooks are created one at a
    /// time until one has been created, and freely after that.
    /// </summary>
    internal static class C1Books
    {
        private static readonly object _locker = new object();
        private static volatile bool _licenseChecked;

        /// <summary>
        /// Creates a new, empty workbook
        /// </summary>
        /// <returns>The workbook</returns>
        public static C1XLBook Create()
        {
            if (_licenseChecked) {
                return new C1XLBook();
            }
            lock (_locker) {
                // Only set once a workbook has been created, so a failed check is made again under the lock
                var book = new C1XLBook();
                _licenseChecked = true;
                return book;
            }
        }
    }
}
