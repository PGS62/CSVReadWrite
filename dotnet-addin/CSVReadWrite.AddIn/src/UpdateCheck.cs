using System;
using System.IO;
using System.Net;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

namespace CSVReadWrite.AddIn
{
    // Whether a later version than this one has been released: the second sentence of the line that
    // CSVRead() and CSVWrite() return when called with no arguments (AddInInfo.VersionLine).
    //
    // This is the add-in's only connection to the internet other than CSVRead's download of a
    // FileName that is a web address, and it is made only when CSVRead or CSVWrite is called with no
    // arguments, or ComServer.Version is called. It reads the small file VersionsUrl from the
    // documentation site, which the documentation build writes at each release, and sends nothing
    // else. modCSVReadWrite.bas does the same.
    internal static class UpdateCheck
    {
        internal const string VersionsUrl = "https://pgs62.github.io/CSVReadWrite/versions.js";
        internal const string ReleasesUrl = "https://github.com/PGS62/CSVReadWrite/releases/latest";
        internal const string CouldNotCheck = "Could not check for a later version.";
        private const int TimeoutMilliseconds = 2000;
        // A failed check is tried again after this long; a successful one is kept until Excel closes.
        private static readonly TimeSpan RetryAfter = TimeSpan.FromMinutes(1);

        // The outcome of the last check is kept in an environment variable of the Excel process,
        // not in a static field: the add-in's worksheet functions and its COM class (CreateObject
        // from VBA) each have their own copy of this class's static fields, but share the process's
        // environment, so one check serves both. The value is "latest:<version>" or
        // "failed:<UTC ticks>".
        private const string CacheVariable = "CSVREADWRITE_UPDATE_CHECK";

        // The status sentence if it is known without connecting (the latest version was found
        // earlier, or the last attempt failed less than RetryAfter ago), else null.
        internal static string CachedStatus(string current)
        {
            string cache = Environment.GetEnvironmentVariable(CacheVariable);
            if (cache == null) return null;
            if (cache.StartsWith("latest:", StringComparison.Ordinal)) return Status(current, cache.Substring(7));
            long ticks;
            if (cache.StartsWith("failed:", StringComparison.Ordinal) && long.TryParse(cache.Substring(7), out ticks) &&
                DateTime.UtcNow - new DateTime(ticks, DateTimeKind.Utc) < RetryAfter)
                return CouldNotCheck;
            return null;
        }

        // The status sentence, connecting if need be. Takes at most about TimeoutMilliseconds.
        internal static string GetStatus(string current)
        {
            string cached = CachedStatus(current);
            if (cached != null) return cached;
            string latest = null;
            try
            {
                Task<string> fetch = Task.Run(() => Fetch());
                if (fetch.Wait(TimeoutMilliseconds)) latest = ParseNewest(fetch.Result);
            }
            catch (Exception)
            {
                // No connection, a proxy that refuses, a changed file: the line just says so.
            }
            Environment.SetEnvironmentVariable(CacheVariable,
                latest != null ? "latest:" + latest : "failed:" + DateTime.UtcNow.Ticks.ToString(System.Globalization.CultureInfo.InvariantCulture));
            return latest == null ? CouldNotCheck : Status(current, latest);
        }

        private static string Fetch()
        {
            // In Excel, which has no .NET target framework of its own, .NET uses its old defaults and
            // doesn't offer TLS 1.2, which GitHub requires. (The test harness, a .NET 4.8 program,
            // offers it anyway, so it didn't show the problem.)
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
            var request = (HttpWebRequest)WebRequest.Create(VersionsUrl);
            request.Timeout = TimeoutMilliseconds;
            request.ReadWriteTimeout = TimeoutMilliseconds;
            request.UserAgent = "CSVReadWrite/" + AddInInfo.Version;
            // The Windows proxy settings, as for Edge; signed in as the user if the proxy asks.
            request.Proxy = WebRequest.GetSystemWebProxy();
            request.Proxy.Credentials = CredentialCache.DefaultCredentials;
            request.Headers.Add(HttpRequestHeader.CacheControl, "no-cache");
            using (var response = (HttpWebResponse)request.GetResponse())
            using (var reader = new StreamReader(response.GetResponseStream()))
            {
                return reader.ReadToEnd();
            }
        }

        // The newest released version in the documentation site's versions.js, which has a line
        // such as  var DOCUMENTER_NEWEST = "v1.0.4";  Null if there is none.
        internal static string ParseNewest(string versionsJs)
        {
            if (versionsJs == null) return null;
            Match m = Regex.Match(versionsJs, @"DOCUMENTER_NEWEST\s*=\s*""v?(\d+(?:\.\d+){1,3})""");
            return m.Success ? m.Groups[1].Value : null;
        }

        // The sentence comparing this version, current, with the latest release, latest.
        internal static string Status(string current, string latest)
        {
            Version c, l;
            if (!System.Version.TryParse(current, out c) || !System.Version.TryParse(latest, out l)) return CouldNotCheck;
            int cmp = Normalise(c).CompareTo(Normalise(l));
            if (cmp == 0) return "This is the latest version.";
            if (cmp < 0) return "A later version, " + latest + ", is available from " + ReleasesUrl + ".";
            return "This is later than the latest release, " + latest + ".";
        }

        // So that 1.0 and 1.0.0 compare equal (System.Version treats a missing part as -1).
        private static Version Normalise(Version v)
        {
            return new Version(v.Major, v.Minor, Math.Max(v.Build, 0), Math.Max(v.Revision, 0));
        }
    }
}
