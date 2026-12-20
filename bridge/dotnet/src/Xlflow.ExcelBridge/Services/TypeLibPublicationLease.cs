using System.Security.Cryptography;
using System.Text;

namespace Xlflow.ExcelBridge.Services;

// A synchronous publication lease. Never carry it across an await: Mutex
// acquisition and release must run on the same thread, including error cleanup.
internal sealed class TypeLibPublicationLease : IDisposable
{
    private Mutex? _mutex;
    private readonly int _ownerThread;

    private TypeLibPublicationLease(Mutex mutex)
    {
        _mutex = mutex;
        _ownerThread = Environment.CurrentManagedThreadId;
    }

    internal static string MutexName(string outputDir)
    {
        var canonical = Path.TrimEndingDirectorySeparator(Path.GetFullPath(outputDir));
        if (OperatingSystem.IsWindows())
        {
            canonical = canonical.ToUpperInvariant();
        }
        var hash = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(canonical)));
        return (OperatingSystem.IsWindows() ? @"Global\" : "") + "xlflow-typelib-" + hash;
    }

    internal static TypeLibPublicationLease Acquire(string outputDir, CancellationToken cancellationToken)
        => Acquire(outputDir, null, cancellationToken);

    internal static TypeLibPublicationLease Acquire(string outputDir, Action? waitBlocked, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var mutex = new Mutex(false, MutexName(outputDir));
        var owned = false;
        try
        {
            try
            {
                while (!mutex.WaitOne(TimeSpan.FromMilliseconds(100)))
                {
                    waitBlocked?.Invoke();
                    cancellationToken.ThrowIfCancellationRequested();
                }
                owned = true;
            }
            catch (AbandonedMutexException)
            {
                // The prior publisher terminated. We own the mutex now and the
                // caller's ordinary stale-generated cleanup starts a fresh attempt.
                owned = true;
            }
            cancellationToken.ThrowIfCancellationRequested();
            return new TypeLibPublicationLease(mutex);
        }
        catch
        {
            if (owned)
            {
                mutex.ReleaseMutex();
            }
            mutex.Dispose();
            throw;
        }
    }

    public void Dispose()
    {
        var mutex = _mutex;
        if (mutex is null)
        {
            return;
        }
        if (Environment.CurrentManagedThreadId != _ownerThread)
        {
            throw new InvalidOperationException("TypeLib publication must be released by its acquiring thread.");
        }
        _mutex = null;
        try
        {
            mutex.ReleaseMutex();
        }
        finally
        {
            mutex.Dispose();
        }
    }
}
