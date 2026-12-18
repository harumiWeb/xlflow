using System.Diagnostics.CodeAnalysis;
using Xlflow.ExcelBridge.Services;

namespace Xlflow.ExcelBridge.Tests;

public sealed class TypeLibPublicationLeaseTests
{
    [Fact]
    public void PreCanceledLeaseDoesNotEnterTheWaitLoop()
    {
        using var cancel = new CancellationTokenSource();
        cancel.Cancel();
        var waited = false;
        Assert.Throws<OperationCanceledException>(() => TypeLibPublicationLease.Acquire(
            Path.Combine(Path.GetTempPath(), "xlflow-publication-" + Guid.NewGuid().ToString("N")), () => waited = true, cancel.Token));
        Assert.False(waited);
    }

    [Fact]
    public void CanonicalDirectoryKeysMatchCaseAndDotAliases()
    {
        var dir = Path.Combine(Path.GetTempPath(), "xlflow-publication", "catalog");
        var alias = Path.Combine(dir, ".", "child", "..");
        Assert.Equal(TypeLibPublicationLease.MutexName(dir), TypeLibPublicationLease.MutexName(alias));
        if (OperatingSystem.IsWindows())
        {
            Assert.Equal(TypeLibPublicationLease.MutexName(dir), TypeLibPublicationLease.MutexName(dir.ToUpperInvariant()));
        }
        Assert.NotEqual(TypeLibPublicationLease.MutexName(dir), TypeLibPublicationLease.MutexName(dir + "-other"));
    }

    [Fact]
    public void SameDirectoryIsExclusiveButDifferentDirectoryIsIndependent()
    {
        var dir = Path.Combine(Path.GetTempPath(), "xlflow-publication-" + Guid.NewGuid().ToString("N"));
        using var owner = TypeLibPublicationLease.Acquire(dir, CancellationToken.None);
        OnThread(() =>
        {
            using var same = new Mutex(false, TypeLibPublicationLease.MutexName(Path.Combine(dir, ".")));
            var unexpectedlyAcquired = same.WaitOne(0);
            if (unexpectedlyAcquired)
            {
                same.ReleaseMutex();
            }
            Assert.False(unexpectedlyAcquired);
            using var independent = TypeLibPublicationLease.Acquire(dir + "-other", CancellationToken.None);
        });
    }

    [Fact]
    [SuppressMessage("Design", "CA1031", Justification = "Capture worker-thread assertions and failures for the test thread.")]
    public void CanceledWaitDoesNotReleaseTheOwnersMutex()
    {
        var dir = Path.Combine(Path.GetTempPath(), "xlflow-publication-" + Guid.NewGuid().ToString("N"));
        using var owner = TypeLibPublicationLease.Acquire(dir, CancellationToken.None);
        using var cancellation = new CancellationTokenSource();
        using var ready = new ManualResetEventSlim();
        Exception? failure = null;
        var waiter = new Thread(() =>
        {
            try
            {
                Assert.Throws<OperationCanceledException>(() => TypeLibPublicationLease.Acquire(dir, ready.Set, cancellation.Token));
            }
            catch (Exception ex)
            {
                failure = ex;
            }
        });
        waiter.Start();
        Assert.True(ready.Wait(TimeSpan.FromSeconds(10)));
        cancellation.Cancel();
        Assert.True(waiter.Join(TimeSpan.FromSeconds(10)));
        Assert.Null(failure);
        OnThread(() =>
        {
            using var probe = new Mutex(false, TypeLibPublicationLease.MutexName(dir));
            var unexpectedlyAcquired = probe.WaitOne(0);
            if (unexpectedlyAcquired) { probe.ReleaseMutex(); }
            Assert.False(unexpectedlyAcquired);
        });
    }

    [Fact]
    public void ReleaseRequiresOwnerThreadAndExceptionScopeReleases()
    {
        var dir = Path.Combine(Path.GetTempPath(), "xlflow-publication-" + Guid.NewGuid().ToString("N"));
        using (var owner = TypeLibPublicationLease.Acquire(dir, CancellationToken.None))
        {
            OnThread(() => Assert.Throws<InvalidOperationException>(owner.Dispose));
        }
        OnThread(() =>
        {
            Assert.Throws<InvalidOperationException>((Action)(() =>
            {
                using var lease = TypeLibPublicationLease.Acquire(dir, CancellationToken.None);
                throw new InvalidOperationException("publication failed");
            }));
        });
        using var reacquired = TypeLibPublicationLease.Acquire(dir, CancellationToken.None);
    }

    [Fact]
    public void AbandonedPublisherCanBeRecoveredAndReleased()
    {
        var dir = Path.Combine(Path.GetTempPath(), "xlflow-publication-" + Guid.NewGuid().ToString("N"));
        using var abandoned = new Mutex(false, TypeLibPublicationLease.MutexName(dir));
        OnThread(() => Assert.True(abandoned.WaitOne(0)));
        using (var recovered = TypeLibPublicationLease.Acquire(dir, CancellationToken.None))
        {
            // The original publisher thread exited without releasing ownership.
        }
        OnThread(() =>
        {
            using var next = TypeLibPublicationLease.Acquire(dir, CancellationToken.None);
        });
    }

    [Fact]
    public void OutputNamesAreGenerationSpecificAndStayInCleanupPattern()
    {
        var first = TypeLibImporterService.GenerationOutputName("excel.generated.json", "generation1");
        var second = TypeLibImporterService.GenerationOutputName("excel.generated.json", "generation2");
        Assert.NotEqual(first, second);
        Assert.Equal("excel.generation1.generated.json", first);
        Assert.EndsWith(".generated.json", first);
        Assert.Throws<ArgumentException>(() => TypeLibImporterService.GenerationOutputName("../other.json", "generation1"));
    }

    [SuppressMessage("Design", "CA1031", Justification = "Capture worker-thread assertions and failures for the test thread.")]
    private static void OnThread(Action action)
    {
        Exception? failure = null;
        var thread = new Thread(() =>
        {
            try { action(); }
            catch (Exception ex) { failure = ex; }
        });
        thread.Start();
        Assert.True(thread.Join(TimeSpan.FromSeconds(10)), "Publication thread did not finish.");
        Assert.Null(failure);
    }

    [Fact]
    [SuppressMessage("Design", "CA1031", Justification = "Capture worker-thread assertions and failures for the test thread.")]
    public void SerializedPublicationsKeepOutputAndManifestGenerationTogether()
    {
        var tempRoot = Path.GetFullPath(Path.GetTempPath());
        var dir = Path.Combine(tempRoot, "xlflow-publication-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        using var firstWritten = new ManualResetEventSlim();
        using var finishFirst = new ManualResetEventSlim();
        Exception? firstFailure = null;
        var first = new Thread(() =>
        {
            try
            {
                using var lease = TypeLibPublicationLease.Acquire(dir, CancellationToken.None);
                TypeLibImporterService.RemoveStaleGeneratedFiles(dir);
                var output = TypeLibImporterService.GenerationOutputName("excel.generated.json", "generation1");
                File.WriteAllText(Path.Combine(dir, output), "version1");
                firstWritten.Set();
                Assert.True(finishFirst.Wait(TimeSpan.FromSeconds(10)));
                File.WriteAllText(Path.Combine(dir, "manifest.json"), output);
            }
            catch (Exception ex)
            {
                firstFailure = ex;
                firstWritten.Set();
            }
        });
        try
        {
            first.Start();
            try
            {
                Assert.True(firstWritten.Wait(TimeSpan.FromSeconds(10)));
                Assert.Null(firstFailure);
                // A second publisher cannot enter stale cleanup while output1 is
                // written but manifest1 is pending. A canceled contender proves it
                // cannot change that stage, without timing an attempted file write.
                OnThread(() =>
                {
                    using var cancel = new CancellationTokenSource();
                    Assert.Throws<OperationCanceledException>(() => TypeLibPublicationLease.Acquire(dir, cancel.Cancel, cancel.Token));
                });
            }
            finally
            {
                finishFirst.Set();
                Assert.True(first.Join(TimeSpan.FromSeconds(10)));
            }
            Assert.Null(firstFailure);
            File.WriteAllText(Path.Combine(dir, "keep.txt"), "unrelated");
            using (var lease = TypeLibPublicationLease.Acquire(dir, CancellationToken.None))
            {
                TypeLibImporterService.RemoveStaleGeneratedFiles(dir);
                var output = TypeLibImporterService.GenerationOutputName("excel.generated.json", "generation2");
                File.WriteAllText(Path.Combine(dir, output), "version2");
                File.WriteAllText(Path.Combine(dir, "manifest.json"), output);
            }
            var published = File.ReadAllText(Path.Combine(dir, "manifest.json"));
            Assert.Equal("version2", File.ReadAllText(Path.Combine(dir, published)));
            Assert.False(File.Exists(Path.Combine(dir, "excel.generation1.generated.json")));
            Assert.True(File.Exists(Path.Combine(dir, "keep.txt")));
        }
        finally
        {
            Assert.StartsWith(Path.TrimEndingDirectorySeparator(tempRoot) + Path.DirectorySeparatorChar, Path.GetFullPath(dir), StringComparison.OrdinalIgnoreCase);
            Directory.Delete(dir, recursive: true);
        }
    }
}
