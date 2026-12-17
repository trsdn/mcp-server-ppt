using System.ComponentModel;
using System.Text.Json;
using LocalDecisions;
using PptMcp.Service;
using Spectre.Console.Cli;

namespace PptMcp.CLI.Commands;

internal sealed class DecisionCommand : Command<DecisionCommand.Settings>
{
    internal const string SetUsage =
        "pptcli decision set [--preset ms11|luna] [--endpoint <URL>] [--format systemone|decisions] [--model <MODEL>] " +
        "[--auth gh|none|env:VARIABLE] [--account <GH_LOGIN>] [--escalate auto|luna|ms11|none|<MODEL>]. " +
        "An empty value clears a field; environment variables still override saved values.";

    public override int Execute(CommandContext context, Settings settings, CancellationToken cancellationToken)
    {
        try
        {
            var action = settings.Action.Trim().ToLowerInvariant();
            if (action == "set" && !settings.HasSetOptions)
            {
                // Never write the configuration when nothing was passed.
                Console.WriteLine(JsonSerializer.Serialize(
                    new { success = false, error = "Nothing to set.", usage = SetUsage },
                    ServiceProtocol.JsonOptions));
                return 1;
            }

            var result = action switch
            {
                "status" => LocalDecision.Status(),
                "enable" => LocalDecision.SetEnabled(true),
                "disable" => LocalDecision.SetEnabled(false),
                "reset" => LocalDecision.Reset(),
                "set" => LocalDecision.Configure(settings.Endpoint, settings.Format, settings.Model, settings.Auth,
                    settings.Escalate, settings.Account, settings.Preset),
                _ => throw new ArgumentException("Action must be status, enable, disable, reset or set.")
            };

            Console.WriteLine(JsonSerializer.Serialize(result, ServiceProtocol.JsonOptions));
            return 0;
        }
        catch (Exception ex) when (ex is ArgumentException or InvalidOperationException or IOException or UnauthorizedAccessException)
        {
            Console.WriteLine(JsonSerializer.Serialize(
                new { success = false, error = ex.Message },
                ServiceProtocol.JsonOptions));
            return 1;
        }
    }

    internal sealed class Settings : CommandSettings
    {
        [CommandArgument(0, "<ACTION>")]
        [Description("Decision settings action: status, enable, disable, reset or set")]
        public string Action { get; init; } = string.Empty;

        [CommandOption("--preset <PRESET>")]
        [Description("Endpoint preset: ms11 (System One) or luna (Decisions); sets endpoint, format, model and gh auth (set only)")]
        public string? Preset { get; init; }

        [CommandOption("--endpoint <URL>")]
        [Description("Decision endpoint URL (set only)")]
        public string? Endpoint { get; init; }

        [CommandOption("--format <FORMAT>")]
        [Description("Endpoint format: systemone or decisions (set only)")]
        public string? Format { get; init; }

        [CommandOption("--model <MODEL>")]
        [Description("Decision model ID (set only)")]
        public string? Model { get; init; }

        [CommandOption("--auth <AUTH>")]
        [Description("Authentication: gh, none or env:VARIABLE (set only)")]
        public string? Auth { get; init; }

        [CommandOption("--account <LOGIN>")]
        [Description("GitHub CLI account for gh authentication; empty uses the active account (set only)")]
        public string? Account { get; init; }

        [CommandOption("--escalate <MODEL>")]
        [Description("Escalation: auto, luna, ms11, none or a model ID (set only)")]
        public string? Escalate { get; init; }

        internal bool HasSetOptions =>
            Preset is not null || Endpoint is not null || Format is not null || Model is not null
            || Auth is not null || Account is not null || Escalate is not null;
    }
}
