/*
 * Copyright (C) 2004-2026 AMain.com, Inc.
 * All Rights Reserved
 *
 * See LICENSE.txt for details or visit http://www.opensource.org/licenses/ms-pl.html for MS-PL and http://opensource.org/licenses/Apache-2.0 for Apache 2.0.
 */

using NUnit.Framework;

// Run every test in parallel with the others, including the tests within one fixture. Each test gets its own
// instance of its fixture, so that fields a SetUp method fills in are not shared between tests running at the
// same time. A test that changes anything static (the thread culture is fine, it is per thread) has to be marked
// [NonParallelizable].
[assembly: Parallelizable(ParallelScope.All)]
[assembly: FixtureLifeCycle(LifeCycle.InstancePerTestCase)]
