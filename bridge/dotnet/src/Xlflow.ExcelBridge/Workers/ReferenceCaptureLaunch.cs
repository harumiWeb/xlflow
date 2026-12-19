using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using Microsoft.Win32;

namespace Xlflow.ExcelBridge.Workers;

[SuppressMessage("Interoperability", "CA1416:Validate platform compatibility", Justification = "Capture is a Windows-only optional operation.")]
internal static class ReferenceCaptureLaunch
{
    internal static ProcessStartInfo Excel()
    {
        var type = Type.GetTypeFromProgID("Excel.Application") ?? throw new InvalidOperationException("Excel is not registered");
        using var key = Registry.ClassesRoot.OpenSubKey($@"CLSID\{type.GUID:B}\LocalServer32");
        var executable = RegisteredExecutable(key?.GetValue(null) as string ?? "");
        if (!File.Exists(executable)) { throw new InvalidOperationException("Registered Excel executable is unavailable"); }
        var version = FileVersionInfo.GetVersionInfo(executable);
        if (!string.Equals(version.OriginalFilename, "EXCEL.EXE", StringComparison.OrdinalIgnoreCase) ||
            version.ProductName?.StartsWith("Microsoft", StringComparison.OrdinalIgnoreCase) != true)
        { throw new InvalidOperationException("Registered server is not a recognized Excel executable"); }
        var info = new ProcessStartInfo(executable) { RedirectStandardInput = true, RedirectStandardOutput = true, RedirectStandardError = true };
        info.ArgumentList.Add("/x");
        info.ArgumentList.Add("/automation");
        return info;
    }

    internal static string RegisteredExecutable(string command)
    {
        command = Environment.ExpandEnvironmentVariables(command.Trim());
        string path;
        if (command.StartsWith('"'))
        {
            var end = command.IndexOf('"', 1);
            if (end < 0 || end + 1 < command.Length && !char.IsWhiteSpace(command[end + 1])) { throw new InvalidOperationException("Invalid registered Excel command"); }
            path = command[1..end];
        }
        else
        {
            var end = command.IndexOf(".exe", StringComparison.OrdinalIgnoreCase);
            while (end >= 0)
            {
                var candidate = command[..(end + 4)];
                if ((end + 4 == command.Length || char.IsWhiteSpace(command[end + 4])) &&
                    string.Equals(Path.GetFileName(candidate), "EXCEL.EXE", StringComparison.OrdinalIgnoreCase)) { break; }
                var remainder = command[(end + 4)..].TrimStart();
                if (end + 4 < command.Length && char.IsWhiteSpace(command[end + 4]) &&
                    (remainder.StartsWith('/') || remainder.StartsWith('\\') || remainder.StartsWith('-') || remainder.Contains(':')))
                { throw new InvalidOperationException("Registered Excel command cannot be an executable wrapper"); }
                // An .exe component followed by a directory separator (possibly
                // after spaces) is part of a path; a wrapper token is not.
                var nextSeparator = command.IndexOfAny(['\\', '/'], end + 4);
                var nextExecutable = command.IndexOf(".exe", end + 4, StringComparison.OrdinalIgnoreCase);
                if (nextSeparator < 0 || nextExecutable < 0 || nextSeparator > nextExecutable)
                { throw new InvalidOperationException("Invalid registered Excel command"); }
                end = nextExecutable;
            }
            if (end < 0) { throw new InvalidOperationException("Invalid registered Excel command"); }
            path = command[..(end + 4)];
        }
        if (!Path.IsPathFullyQualified(path) || !string.Equals(Path.GetFileName(path), "EXCEL.EXE", StringComparison.OrdinalIgnoreCase))
        { throw new InvalidOperationException("Registered Excel path must be an absolute EXCEL.EXE path"); }
        return Path.GetFullPath(path);
    }
}
