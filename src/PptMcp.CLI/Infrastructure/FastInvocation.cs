using System.Globalization;
using System.Text.Json;
using FastCli;
using LocalDecisions;
using PptMcp.CLI.Commands;
using PptMcp.Service;
using Spectre.Console;
using Spectre.Console.Cli;

namespace PptMcp.CLI.Infrastructure;

internal sealed class FastInvocation(Func<ServiceRequest, Task<ServiceResponse>> send,
    TextReader input, TextWriter output, TextWriter error, CancellationToken cancellation)
{
    private static readonly AsyncLocal<FastInvocation?> Current = new();
    internal static void MarkupLine(string markup)
    {
        if (Current.Value is { } call)
            call.Writer.WriteLine(Markup.Remove(markup));
        else
            AnsiConsole.MarkupLine(markup);
    }
    internal static TextReader Input => Current.Value?.Reader ?? Console.In;
    internal static TextWriter Output => Current.Value?.Writer ?? Console.Out;
    internal static TextWriter Error => Current.Value?.ErrorWriter ?? Console.Error;
    internal static ServiceClient? Connect() => Current.Value is { } call ? new ServiceClient(call.SendAsync) : null;

    private TextReader Reader => input;
    private TextWriter Writer => output;
    private TextWriter ErrorWriter => error;

    private Task<ServiceResponse> SendAsync(ServiceRequest request)
    {
        cancellation.ThrowIfCancellationRequested();
        return send(request).WaitAsync(ServiceClient.DefaultRequestTimeout, cancellation);
    }

    internal static async Task<string[]> RunAsync(string[] args, string stdin,
        Func<ServiceRequest, Task<ServiceResponse>> dispatch, CancellationToken token)
    {
        if (args.Length == 0)
        {
            // An env: provider belongs to the caller; never reuse a daemon's process-local credentials.
            var settings = JsonSerializer.SerializeToElement(LocalDecision.Status());
            return settings.TryGetProperty("auth", out var auth) && auth.GetString() is "gh" or "none"
                ? [FastRoute.Fingerprint()] : [];
        }
        if (!FastRoute.Eligible(args))
            throw new ArgumentException("Unsupported native CLI command.");

        using var authScope = LocalDecision.RestrictDaemonAuth();
        using var reader = new StringReader(stdin);
        using var stdout = new StringWriter(CultureInfo.InvariantCulture);
        using var stderr = new StringWriter(CultureInfo.InvariantCulture);
        var previous = Current.Value;
        Current.Value = new FastInvocation(dispatch, reader, stdout, stderr, token);
        try
        {
            var app = new CommandApp();
            app.Configure(config =>
            {
                var console = AnsiConsole.Create(new AnsiConsoleSettings { Out = new AnsiConsoleOutput(stdout) });
                config.ConfigureConsole(console);
                config.SetApplicationName(FastRoute.Tool);
                config.SetExceptionHandler((ex, _) => console.MarkupLine($"[red]Unhandled error:[/] {ex.Message.EscapeMarkup()}"));
                config.AddCommand<BatchCommand>("batch");
                config.AddCommand<DecisionChooseCommand>("choose");
                config.AddCommand<DecisionRunCommand>("run");
                config.AddCommand<DecisionVerifyCommand>("verify");
                config.AddBranch("session", branch =>
                {
                    branch.AddCommand<SessionListCommand>("list");
                    branch.AddCommand<SessionOpenCommand>("open");
                    branch.AddCommand<SessionCreateCommand>("create");
                    branch.AddCommand<SessionCloseCommand>("close");
                    branch.AddCommand<SessionSaveCommand>("save");
                });
            });
            var code = await app.RunAsync(DecisionRunCommand.NormalizeStdinArguments(args), token);
            return [code.ToString(CultureInfo.InvariantCulture), stdout.ToString(), stderr.ToString()];
        }
        finally
        {
            Current.Value = previous;
        }
    }
}
