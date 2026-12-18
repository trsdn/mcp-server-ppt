using System.Diagnostics;
using System.IO.Pipes;
using System.Security.Principal;
using System.Text;
using FastCli;

return await RunAsync(args);

[System.Diagnostics.CodeAnalysis.SuppressMessage("ErrorHandling", "EXL002",
    Justification = "The process boundary prints the transport failure to stderr and exits nonzero, without replaying a possible write.")]
static async Task<int> RunAsync(string[] args)
{
    try
    {
        var filtered = args.Where(arg => !arg.Equals("-q", StringComparison.OrdinalIgnoreCase)
            && !arg.Equals("--quiet", StringComparison.OrdinalIgnoreCase)).ToArray();
        if ((filtered.Length < args.Length || Console.IsOutputRedirected) && FastRoute.Eligible(filtered))
        {
            using var identity = WindowsIdentity.GetCurrent();
            var sid = identity.User?.Value ?? throw new InvalidOperationException("Cannot resolve the current user.");
            var name = Environment.GetEnvironmentVariable(FastRoute.Product + "_CLI_PIPE") ?? $"{FastRoute.PipePrefix}-cli-{sid}";
            using var pipe = new NamedPipeClientStream(".", name, PipeDirection.InOut,
                PipeOptions.CurrentUserOnly | PipeOptions.Asynchronous);
            var result = await FastClient.TryRunAsync(pipe, filtered, Console.In);
            if (result is not null)
            {
                TraceRoute("native");
                Console.OutputEncoding = Encoding.UTF8;
                Console.Write(result.Output);
                Console.Error.Write(result.Error);
                return result.ExitCode;
            }
        }

        TraceRoute("managed");
        var start = new ProcessStartInfo(Path.Combine(AppContext.BaseDirectory, FastRoute.Tool + ".exe"))
        {
            UseShellExecute = false
        };
        foreach (var arg in args)
            start.ArgumentList.Add(arg);
        using var process = Process.Start(start) ?? throw new InvalidOperationException("Could not start the managed CLI.");
        await process.WaitForExitAsync();
        return process.ExitCode;
    }
    catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.ComponentModel.Win32Exception
        or InvalidOperationException or ArgumentException or OperationCanceledException or System.Text.Json.JsonException)
    {
        Console.Error.WriteLine($"{FastRoute.Tool}-fast: {ex.Message} The command was not retried.");
        return 1;
    }
}

static void TraceRoute(string route)
{
    if (Environment.GetEnvironmentVariable(FastRoute.Product + "_CLI_TRACE") == "1")
        Console.Error.WriteLine($"{FastRoute.Tool}-fast: {route}");
}
