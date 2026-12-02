using System;
using System.Linq;
using System.Reflection;
using Serilog;

namespace CrystalReportService.Infrastructure
{
    /// <summary>
    /// Lets the service run on whichever SAP Crystal Reports 13.x runtime the host has.
    ///
    /// The service is built against CrystalDecisions.* 13.0.2000.0 (CRRuntime SP19), and
    /// those assemblies load from the host's GAC. The fleet is mixed: the internal server
    /// and dev machines carry 13.0.2000.0, Cheran carries only 13.0.4000.0 (SP32+), and the
    /// runtime installs no publisher policy between them. A binding redirect in Web.config
    /// fixes one kind of host and breaks the other: the 10-Sep-2026 redirect to 13.0.4000.0
    /// (for Cheran) took every 13.0.2000.0 host down with FileNotFoundException -- the
    /// internal server's /api/health returned HTTP 500 and no Crystal report rendered,
    /// PO included (root-caused 25-Sep-2026).
    ///
    /// So Web.config carries no Crystal redirect. When an exact-version bind of a
    /// CrystalDecisions.* 13.x assembly fails, AssemblyResolve fires and this loads the
    /// same assembly at whichever 13.x version is installed. Hosts that already have the
    /// requested version never reach this handler.
    ///
    /// This cannot override a Crystal redirect that is still in a host's deployed
    /// Web.config: config policy applies to the handler's own Assembly.Load calls too
    /// (verified 25-Sep-2026). So when deploying this build, deploy its Web.config as
    /// well -- do not keep an older one that still carries the redirect.
    /// </summary>
    public static class CrystalAssemblyResolver
    {
        private const string CrystalPublicKeyToken = "692fbea5521e1304";

        // Newest first. 13.0.4000.0 = SP30 and later; 13.0.3500.0 = SP25-SP29;
        // 13.0.2000.0 = SP19-SP24 (what the service is built against).
        private static readonly Version[] CandidateVersions =
        {
            new Version(13, 0, 4000, 0),
            new Version(13, 0, 3500, 0),
            new Version(13, 0, 2000, 0),
        };

        // Assembly.Load inside the handler can itself fail and re-enter the handler;
        // this stops that recursing.
        [ThreadStatic] private static bool _resolving;

        private static int _registered;

        public static void Register()
        {
            if (System.Threading.Interlocked.Exchange(ref _registered, 1) == 1)
                return;
            AppDomain.CurrentDomain.AssemblyResolve += OnAssemblyResolve;
        }

        private static Assembly OnAssemblyResolve(object sender, ResolveEventArgs args)
        {
            if (_resolving)
                return null;

            AssemblyName requested;
            try { requested = new AssemblyName(args.Name); }
            catch (Exception) { return null; }

            if (!IsCrystalAssembly(requested))
                return null;

            _resolving = true;
            try
            {
                foreach (var version in CandidateVersions.Where(v => v != requested.Version))
                {
                    var candidate = new AssemblyName(requested.FullName) { Version = version };
                    try
                    {
                        var loaded = Assembly.Load(candidate);
                        Log.Information(
                            "CrystalAssemblyResolver: {Requested} not installed; using {Loaded}.",
                            requested.FullName, loaded.FullName);
                        return loaded;
                    }
                    catch (Exception)
                    {
                        // Not this version either -- try the next.
                    }
                }

                Log.Error(
                    "CrystalAssemblyResolver: no installed 13.x version of {Requested} (tried {Versions}). " +
                    "Install the SAP Crystal Reports runtime for .NET (64-bit).",
                    requested.Name, string.Join(", ", CandidateVersions.Select(v => v.ToString())));
                return null;
            }
            finally
            {
                _resolving = false;
            }
        }

        private static bool IsCrystalAssembly(AssemblyName name)
        {
            if (name.Name == null || !name.Name.StartsWith("CrystalDecisions.", StringComparison.OrdinalIgnoreCase))
                return false;
            // Satellite resource probes (CrystalDecisions.*.resources) failing is normal:
            // the runtime falls back to the neutral resources. Leave them alone.
            if (name.Name.EndsWith(".resources", StringComparison.OrdinalIgnoreCase))
                return false;
            if (name.Version != null && name.Version.Major != 13)
                return false;
            var token = name.GetPublicKeyToken();
            return token != null && token.Length > 0
                && string.Concat(token.Select(b => b.ToString("x2"))) == CrystalPublicKeyToken;
        }
    }
}
