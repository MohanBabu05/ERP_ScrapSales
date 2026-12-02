using System;
using System.Threading;
using CrystalReportService.Config;
using CrystalReportService.Services.Exceptions;

namespace CrystalReportService.Services
{
    /// <summary>
    /// SemaphoreSlim-based concurrency limiter. Crystal has a finite report-processing
    /// job limit and degrades badly under unbounded parallelism, so every render must
    /// pass through here. Registered as a singleton — one semaphore for the whole app.
    /// </summary>
    public sealed class ReportConcurrencyGate : IReportConcurrencyGate, IDisposable
    {
        private readonly SemaphoreSlim _semaphore;
        private readonly TimeSpan _timeout;

        public ReportConcurrencyGate(CrystalServiceOptions options)
        {
            _semaphore = new SemaphoreSlim(options.MaxConcurrentReports, options.MaxConcurrentReports);
            _timeout = TimeSpan.FromSeconds(Math.Max(1, options.ConcurrencyAcquireTimeoutSeconds));
        }

        public IDisposable Acquire()
        {
            if (!_semaphore.Wait(_timeout))
                throw CrystalRenderException.Busy();
            return new Slot(_semaphore);
        }

        public void Dispose() => _semaphore.Dispose();

        private sealed class Slot : IDisposable
        {
            private SemaphoreSlim _sem;
            public Slot(SemaphoreSlim sem) => _sem = sem;

            public void Dispose()
            {
                var s = Interlocked.Exchange(ref _sem, null);
                s?.Release();
            }
        }
    }
}
