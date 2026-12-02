using System;

namespace CrystalReportService.Services
{
    /// <summary>Bounds how many reports render at once (Crystal print-job-limit guard).</summary>
    public interface IReportConcurrencyGate
    {
        /// <summary>
        /// Acquires a render slot, blocking up to the configured timeout. Returns a
        /// token whose Dispose() releases the slot. Throws CrystalRenderException.Busy()
        /// (503) if no slot becomes free in time.
        /// </summary>
        IDisposable Acquire();
    }
}
