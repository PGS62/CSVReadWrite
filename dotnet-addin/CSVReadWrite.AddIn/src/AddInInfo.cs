using System;
using System.Reflection;

namespace CSVReadWrite.AddIn
{
    // The line that says which version this is: what CSVRead() and CSVWrite() return in a
    // worksheet formula when called with no arguments, and what ComServer.Version returns. It says
    // too whether a later version has been released (UpdateCheck). modCSVReadWrite.bas returns the
    // same line, with "(VBA module)".
    internal static class AddInInfo
    {
        // The documentation site; /stable/ is the latest release's documentation.
        internal const string DocumentationUrl = "https://pgs62.github.io/CSVReadWrite/stable/";

        // AssemblyInformationalVersion, in AssemblyInfo.cs.
        internal static readonly string Version = ((AssemblyInformationalVersionAttribute)Attribute.GetCustomAttribute(
            typeof(AddInInfo).Assembly, typeof(AssemblyInformationalVersionAttribute))).InformationalVersion;

        // The line, given UpdateCheck's sentence, e.g. "CSVReadWrite 1.0.5 (C# add-in). This is the
        // latest version. Documentation: https://pgs62.github.io/CSVReadWrite/stable/"
        internal static string VersionLine(string updateStatus)
        {
            return "CSVReadWrite " + Version + " (C# add-in). " + updateStatus + " Documentation: " + DocumentationUrl;
        }

        // The line, checking for a later version if need be (at most about 2 seconds, once a session).
        internal static string VersionLine()
        {
            return VersionLine(UpdateCheck.GetStatus(Version));
        }
    }
}
