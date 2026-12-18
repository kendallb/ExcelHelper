/*
 * Copyright (C) 2004 and later AMain.com, Inc.
 * All Rights Reserved
 *
 * See LICENSE.txt for details or visit http://www.opensource.org/licenses/ms-pl.html for MS-PL and http://opensource.org/licenses/Apache-2.0 for Apache 2.0.
 */

#if NET
using System;
using System.Reflection;
#endif
using System.IO;
using C1.Excel;
using ExcelHelper;
using NUnit.Framework;

/// <summary>
/// On .NET (not .NET Framework) the C1 runtime license check looks for the license embedded in the entry assembly
/// of the process. The build embeds one in this test assembly, but the entry assembly is the test runner. VSTest's
/// testhost (dotnet test, Visual Studio) is accepted anyway, but other runners such as Rider's ReSharperTestRunner
/// are not, so every C1 call fails with "The ComponentOne license key is invalid or missing". Pointing the entry
/// assembly at this test assembly for the test run lets the license check pass under any runner.
///
/// The tests run in parallel, and the first license check C1 makes in a process is not safe to make from several
/// threads at once: on .NET 8 some of them fail with an IndexOutOfRangeException or "The ComponentOne license key
/// is invalid or missing". So the first check is made here, on one thread, before any test starts.
/// </summary>
/// <remarks>
/// This fixture is outside any namespace, so NUnit runs it once before and after all tests in the assembly.
/// </remarks>
[SetUpFixture]
public class C1LicenseSetup
{
#if NET
    private const BindingFlags PrivateStatic = BindingFlags.Static | BindingFlags.NonPublic;
    private Assembly _originalEntryAssembly;
    private bool _changed;
#endif

    [OneTimeSetUp]
    public void SetUpLicense()
    {
#if NET
        PointEntryAssemblyAtTests();
#endif

        // Creating a book makes C1 check its license. The check may depend on the assembly that creates the book,
        // so create one from the tests and one from ExcelHelper.C1.
        using (new C1XLBook()) {
        }
        using (var stream = new MemoryStream())
        using (new ExcelFactory().CreateWriter(stream)) {
        }
    }

#if NET
    private void PointEntryAssemblyAtTests()
    {
        var testAssembly = typeof(C1LicenseSetup).Assembly;
        _originalEntryAssembly = Assembly.GetEntryAssembly();
        if (_originalEntryAssembly == testAssembly) {
            return;
        }
        SetEntryAssembly(testAssembly);
        _changed = true;
    }

    [OneTimeTearDown]
    public void RestoreEntryAssembly()
    {
        if (_changed) {
            SetEntryAssembly(_originalEntryAssembly);
        }
    }

    private static void SetEntryAssembly(
        Assembly assembly)
    {
        // .NET 9 and later have a public Assembly.SetEntryAssembly. On .NET 8 the same override is a private field.
        var method = typeof(Assembly).GetMethod("SetEntryAssembly", BindingFlags.Static | BindingFlags.Public);
        if (method != null) {
            method.Invoke(null, new object[] { assembly });
            return;
        }
        var field = typeof(Assembly).GetField("s_overriddenEntryAssembly", PrivateStatic)
            ?? throw new InvalidOperationException("Cannot set the entry assembly on this runtime, so C1 cannot find its license.");
        field.SetValue(null, assembly);
    }
#endif
}
