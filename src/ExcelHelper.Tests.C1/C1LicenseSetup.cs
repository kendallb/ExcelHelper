/*
 * Copyright (C) 2004 and later AMain.com, Inc.
 * All Rights Reserved
 *
 * See LICENSE.txt for details or visit http://www.opensource.org/licenses/ms-pl.html for MS-PL and http://opensource.org/licenses/Apache-2.0 for Apache 2.0.
 */

#if NET
using System;
using System.Reflection;
using NUnit.Framework;

/// <summary>
/// On .NET (not .NET Framework) the C1 runtime license check looks for the license embedded in the entry assembly
/// of the process. The build embeds one in this test assembly, but the entry assembly is the test runner. VSTest's
/// testhost (dotnet test, Visual Studio) is accepted anyway, but other runners such as Rider's ReSharperTestRunner
/// are not, so every C1 call fails with "The ComponentOne license key is invalid or missing". Pointing the entry
/// assembly at this test assembly for the test run lets the license check pass under any runner.
/// </summary>
/// <remarks>
/// This fixture is outside any namespace, so NUnit runs it once before and after all tests in the assembly.
/// </remarks>
[SetUpFixture]
public class C1LicenseSetup
{
    private const BindingFlags PrivateStatic = BindingFlags.Static | BindingFlags.NonPublic;
    private Assembly _originalEntryAssembly;
    private bool _changed;

    [OneTimeSetUp]
    public void PointEntryAssemblyAtTests()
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
}
#endif
