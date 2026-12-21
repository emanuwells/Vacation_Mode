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
        string current = Path.GetFullPath(Directory.GetCurrentDirectory());
        if (String.Equals(current, root, StringComparison.OrdinalIgnoreCase) ||
            current.StartsWith(root + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
        {
            for (int i = 1; i < args.Length; i++)
            {
                string arg = args[i];
                if (arg == "--settings" || arg.StartsWith("--settings=") ||
                    arg == "--setting-sources" || arg.StartsWith("--setting-sources=") ||
                    arg == "--dangerously-skip-permissions" || arg == "--allow-dangerously-skip-permissions" ||
                    arg == "bypassPermissions" || arg == "--permission-mode=bypassPermissions")
                {
                    Console.Error.WriteLine("Chuck: argumento incompatível com as proteções do lançador.");
                    return 2;
                }
            }
            forwarded.Add("--settings");
            forwarded.Add(Path.Combine(adapter.FullName, Directory.Exists(Path.Combine(root, ".git")) || File.Exists(Path.Combine(root, ".git")) ? "settings.json" : "settings.executor.json"));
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
