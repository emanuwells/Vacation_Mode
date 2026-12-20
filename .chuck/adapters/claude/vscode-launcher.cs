using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text.RegularExpressions;

internal static class ChuckClaude
{
    private static int Main(string[] args)
    {
        if (args.Length == 0)
        {
            Console.Error.WriteLine("O VS Code deve indicar o executável do Claude Code.");
            return 2;
        }

        string launcherDir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
        DirectoryInfo adapter = Directory.GetParent(launcherDir);
        string root = adapter.Parent.Parent.Parent.FullName;
        var forwarded = new List<string>();
        if (String.Equals(Directory.GetCurrentDirectory(), root, StringComparison.OrdinalIgnoreCase))
        {
            forwarded.Add("--settings");
            forwarded.Add(Path.Combine(adapter.FullName, "settings.json"));
            forwarded.Add("--append-system-prompt-file");
            forwarded.Add(Path.Combine(root, ".chuck", "AGENTS.md"));
        }
        for (int i = 1; i < args.Length; i++)
            forwarded.Add(args[i]);

        try
        {
            var start = new ProcessStartInfo(args[0], String.Join(" ", forwarded.ConvertAll(QuoteArgument)));
            start.UseShellExecute = false;
            using (var process = Process.Start(start))
            {
                process.WaitForExit();
                return process.ExitCode;
            }
        }
        catch (System.ComponentModel.Win32Exception error)
        {
            Console.Error.WriteLine(error.Message);
            return 2;
        }
    }

    private static string QuoteArgument(string value)
    {
        // Windows doubles backslashes before a quote or at the end of a quoted argument.
        return "\"" + Regex.Replace(value, "(\\\\*)(\"|$)", match =>
            match.Groups[1].Value + match.Groups[1].Value +
            (match.Groups[2].Length == 0 ? "" : "\\\"")) + "\"";
    }
}
