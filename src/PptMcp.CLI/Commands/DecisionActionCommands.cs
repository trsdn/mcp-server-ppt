using System.ComponentModel;
using System.Text.Json;
using PptMcp.CLI.Infrastructure;
using PptMcp.Generated;
using Spectre.Console.Cli;

namespace PptMcp.CLI.Commands;

/// <summary>Options shared by the top-level decision commands (choose, run, verify).</summary>
internal abstract class DecisionCommandSettings : CommandSettings
{
    [CommandOption("-s|--session <SESSION>")]
    [Description("Session ID from 'session open' command")]
    public string SessionId { get; init; } = string.Empty;

    [CommandOption("--allow-cloud")]
    [Description("Permit sending the goal or expectation and step text/slide headings or public labels/action names to a non-local endpoint (--allow-cloud or --allow-cloud true)")]
    public bool AllowCloud { get; init; }

    [CommandOption("--threshold <THRESHOLD>")]
    [Description("Minimum probability, from 0.5 to 1 (default 0.75)")]
    public double? Threshold { get; init; }

    [CommandOption("--model <MODEL>")]
    [Description("Decision model ID or preset (ms11, luna) for this call only")]
    public string? Model { get; init; }

    [CommandOption("--account <LOGIN>")]
    [Description("GitHub CLI account for gh authentication, for this call only")]
    public string? Account { get; init; }

    [CommandOption("--escalate <MODEL>")]
    [Description("Escalation for this call only: auto, luna, ms11, none or a model ID")]
    public string? Escalate { get; init; }

    [CommandOption("-o|--output <PATH>")]
    [Description("Write the JSON result to a file instead of stdout")]
    public string? OutputPath { get; init; }
}

/// <summary>Base for the top-level decision commands: one fixed slide action routed through the generated registry.</summary>
internal abstract class SlideDecisionCommand<TSettings> : ServiceCommandBase<TSettings>
    where TSettings : DecisionCommandSettings
{
    protected abstract string Action { get; }

    protected override string? GetSessionId(TSettings settings) => settings.SessionId;

    protected override string? GetAction(TSettings settings) => Action;

    protected override IReadOnlyList<string> ValidActions => ServiceRegistry.Slide.ValidActions;
}

/// <summary><c>pptcli choose</c>: the same request as <c>pptcli slide choose</c>.</summary>
internal sealed class DecisionChooseCommand : SlideDecisionCommand<DecisionChooseCommand.Settings>
{
    protected override string Action => ServiceRegistry.Slide.ChooseAction;

    protected override (string command, object? args) Route(Settings settings, string action) =>
        ServiceRegistry.Slide.RouteCliArgs(action, goal: settings.Goal, allowCloud: settings.AllowCloud,
            threshold: settings.Threshold, steps: settings.Steps, execute: settings.Execute,
            model: settings.Model, account: settings.Account, escalate: settings.Escalate);

    internal sealed class Settings : DecisionCommandSettings
    {
        [CommandOption("--goal <GOAL>")]
        [Description("Describe the target slide and intended operation")]
        public string? Goal { get; init; }

        [CommandOption("--steps <STEPS>")]
        [Description("Optional JSON array of 1-10 strings or {\"text\",\"args\"} objects (plan mode)")]
        public string? Steps { get; init; }

        [CommandOption("--execute")]
        [Description("Execute the plan in order in this session (plan mode only)")]
        public bool Execute { get; init; }
    }
}

/// <summary><c>pptcli run</c>: resolve slide steps or order approved shape edits.</summary>
internal sealed class DecisionRunCommand : SlideDecisionCommand<DecisionRunCommand.Settings>
{
    protected override string Action => ServiceRegistry.Slide.RunAction;

    protected override (string command, object? args) Route(Settings settings, string action) => BuildRequest(settings);

    internal static (string command, object? args) BuildRequest(Settings settings)
    {
        if (settings.Allowed is not null && (settings.Step is { Length: > 0 } || settings.StepsJson is not null))
            throw new ArgumentException("Use --allowed instead of --step or --steps-json.");

        return ServiceRegistry.Slide.RouteCliArgs(ServiceRegistry.Slide.RunAction, goal: settings.Goal,
            steps: settings.Allowed is null ? BuildSteps(settings.Step, settings.StepsJson, () => FastInvocation.Input) : null,
            allowed: settings.Allowed,
            allowCloud: settings.AllowCloud, threshold: settings.Threshold,
            model: settings.Model, account: settings.Account, escalate: settings.Escalate);
    }

    /// <summary>
    /// Merges --steps-json (a file, '-' for stdin, or an inline JSON array) with repeated --step texts, which are
    /// appended in order. Returns the JSON array the slide run action validates.
    /// </summary>
    internal static string BuildSteps(IReadOnlyList<string>? stepTexts, string? stepsJson, Func<TextReader> stdin)
    {
        var items = new List<JsonElement>();
        if (!string.IsNullOrWhiteSpace(stepsJson))
        {
            var source = stepsJson.Trim();
            var json = source == "-" ? stdin().ReadToEnd()
                : source.StartsWith('[') ? source
                : File.Exists(source) ? File.ReadAllText(source)
                : throw new ArgumentException($"--steps-json file not found: {source}");
            JsonDocument document;
            try
            {
                document = JsonDocument.Parse(json);
            }
            catch (JsonException ex)
            {
                throw new ArgumentException($"--steps-json is not valid JSON: {ex.Message}", ex);
            }

            using (document)
            {
                if (document.RootElement.ValueKind != JsonValueKind.Array)
                    throw new ArgumentException("--steps-json must be a JSON array of strings or {\"text\",\"args\"} objects.");
                items.AddRange(document.RootElement.EnumerateArray().Select(item => item.Clone()));
            }
        }

        foreach (var text in stepTexts ?? [])
            items.Add(JsonSerializer.SerializeToElement(text));

        if (items.Count == 0)
            throw new ArgumentException("Provide at least one --step or --steps-json, or use --allowed instead.");
        return JsonSerializer.Serialize(items);
    }

    /// <summary>
    /// Joins <c>--steps-json -</c> into <c>--steps-json=-</c>, because Spectre.Console.Cli parses a bare
    /// <c>-</c> as an option without a name.
    /// </summary>
    internal static string[] NormalizeStdinArguments(string[] args)
    {
        ArgumentNullException.ThrowIfNull(args);
        var result = new List<string>(args.Length);
        for (var i = 0; i < args.Length; i++)
        {
            if ((string.Equals(args[i], "--steps-json", StringComparison.OrdinalIgnoreCase)
                || args[0] == "batch" && args[i] is "--input" or "-i")
                && i + 1 < args.Length
                && args[i + 1] == "-")
            {
                result.Add(args[0] == "batch" ? "--input=-" : "--steps-json=-");
                i++;
                continue;
            }

            result.Add(args[i]);
        }

        return [.. result];
    }

    internal sealed class Settings : DecisionCommandSettings
    {
        [CommandOption("--goal <GOAL>")]
        [Description("Overall public goal")]
        public string? Goal { get; init; }

        [CommandOption("--step <TEXT>")]
        [Description("One step (repeatable, in order); appended after --steps-json entries")]
        public string[]? Step { get; init; }

        [CommandOption("--steps-json <FILE>")]
        [Description("JSON array of strings or {\"text\",\"args\"} objects: a file, '-' for stdin, or inline JSON")]
        public string? StepsJson { get; init; }

        [CommandOption("--allowed <JSON>")]
        [Description("Instead of steps: inline JSON array of 1-20 {label,action,args} edits in model-chosen order. Use public labels. Local args: slideIndex, shapeName and text (text.set), altText (shape.set-alt-text) or colorHex (shape.set-fill).")]
        public string? Allowed { get; init; }
    }
}

/// <summary><c>pptcli verify</c>: check an expectation against the deck's slide headings.</summary>
internal sealed class DecisionVerifyCommand : SlideDecisionCommand<DecisionVerifyCommand.Settings>
{
    protected override string Action => ServiceRegistry.Slide.VerifyAction;

    protected override (string command, object? args) Route(Settings settings, string action) =>
        ServiceRegistry.Slide.RouteCliArgs(action, expectation: settings.Expect, allowCloud: settings.AllowCloud,
            threshold: settings.Threshold, model: settings.Model, account: settings.Account, escalate: settings.Escalate);

    internal sealed class Settings : DecisionCommandSettings
    {
        [CommandOption("--expect <TEXT>")]
        [Description("Expectation to check, at most 500 characters")]
        public string? Expect { get; init; }
    }
}
