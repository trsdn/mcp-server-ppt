using System.Globalization;
using System.Security.Cryptography;
using System.Text;

namespace FastCli;

internal static class FastRoute
{
    internal const string Tool = "pptcli";
    internal const string Product = "PptMcp";
    internal const string PipePrefix = Product;

    internal static bool Eligible(string[] args) =>
        args.Length > 0 && (args[0] is "choose" or "run" or "verify" or "batch"
            || args is ["session", "list" or "open" or "create" or "close" or "save", ..])
        && ValidInputBindings(args)
        && !args.Any(arg => arg.StartsWith('@') || arg.StartsWith("-o", StringComparison.OrdinalIgnoreCase)
            || arg.Split('=', 2)[0].ToLowerInvariant()
            is "--" or "--help" or "-h" or "-?" or "--version" or "-v" or "--output");

    // Only consume stdin when all bindings are unambiguous. Let the managed parser diagnose the rest.
    private static bool ValidInputBindings(string[] args)
    {
        var batch = args[0] == "batch";
        if (!batch && (args[0] != "run" || !args.Any(arg => arg.StartsWith("--steps-json", StringComparison.OrdinalIgnoreCase))))
            return true;
        HashSet<string> seen = [];
        for (var i = 1; i < args.Length; i++)
        {
            var parts = args[i].Split('=', 2);
            var name = parts[0] switch { "-i" => "--input", "-s" => "--session", var other => other };
            if (!seen.Add(name))
                return false;
            if (name == (batch ? "--stop-on-error" : "--allow-cloud") && parts.Length == 1)
                continue;
            var supported = batch ? name is "--session" or "--input"
                : name is "--session" or "--goal" or "--steps-json" or "--threshold" or "--model" or "--account" or "--escalate";
            if (!supported || parts.Length == 1 && ++i == args.Length)
                return false;
            var value = parts.Length == 2 ? parts[1] : args[i];
            if (string.IsNullOrWhiteSpace(value) || value.StartsWith('-') && !(name is "--input" or "--steps-json" && value == "-"))
                return false;
            if (name == "--threshold" && (!double.TryParse(value, CultureInfo.CurrentCulture, out var threshold)
                || !double.IsFinite(threshold) || threshold is < 0.5 or > 1))
                return false;
        }
        return batch || seen.Contains("--session") && seen.Contains("--goal");
    }

    // The daemon must not use a different decision switch, endpoint, account or config file.
    internal static string Fingerprint()
    {
        var settings = new StringBuilder(Product).Append('|').Append(CultureInfo.CurrentCulture.Name);
        foreach (var suffix in new[] { "DECISIONS", "DECISION_CONFIG", "DECISION_ENDPOINT", "DECISION_MODEL",
                     "DECISION_AUTH", "DECISION_ACCOUNT", "DECISION_FORMAT", "DECISION_ESCALATE" })
        {
            var value = Environment.GetEnvironmentVariable(Product + "_" + suffix);
            if (suffix == "DECISION_CONFIG")
                value = string.IsNullOrEmpty(value) ? Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData)
                    : Path.GetFullPath(value);
            settings.Append('|').Append(value?.Length ?? -1).Append(':').Append(value);
        }
        settings.Append('|').Append(Environment.GetEnvironmentVariable("GH_CONFIG_DIR"))
            .Append('|').Append(Environment.GetEnvironmentVariable("XDG_CONFIG_HOME"));
        return Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(settings.ToString())));
    }

    // File options belong to the caller's working directory, not the service installation directory.
    internal static bool PrepareInput(string[] args)
    {
        var stdin = args[0] == "batch";
        for (var i = 1; i < args.Length; i++)
        {
            var parts = args[i].Split('=', 2);
            var name = parts[0].ToLowerInvariant();
            if (!(args[0] == "batch" && name is "--input" or "-i" || args[0] == "run" && name == "--steps-json"))
                continue;
            if (parts.Length == 1 && ++i == args.Length)
                return false;
            var value = parts.Length == 2 ? parts[1] : args[i];
            stdin = value == "-" || args[0] == "batch" && value.Length == 0;
            if (!stdin && !string.IsNullOrWhiteSpace(value)
                && !(args[0] == "run" && value.TrimStart().StartsWith('[')))
            {
                var path = Path.GetFullPath(value);
                args[i] = parts.Length == 2 ? $"{name}={path}" : path;
            }
        }
        return stdin;
    }
}
