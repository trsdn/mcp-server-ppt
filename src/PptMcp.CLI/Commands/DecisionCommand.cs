using System.ComponentModel;
using System.Text.Json;
using LocalDecisions;
using PptMcp.Service;
using Spectre.Console.Cli;

namespace PptMcp.CLI.Commands;

internal sealed class DecisionCommand : Command<DecisionCommand.Settings>
{
    public override int Execute(CommandContext context, Settings settings, CancellationToken cancellationToken)
    {
        try
        {
            var result = settings.Action.Trim().ToLowerInvariant() switch
            {
                "status" => LocalDecision.Status(),
                "enable" => LocalDecision.SetEnabled(true),
                "disable" => LocalDecision.SetEnabled(false),
                "reset" => LocalDecision.Reset(),
                "set" => LocalDecision.Configure(settings.Endpoint, settings.Format, settings.Model, settings.Auth, settings.Escalate),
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

        [CommandOption("--escalate <MODEL>")]
        [Description("Escalation model, auto or none (set only)")]
        public string? Escalate { get; init; }
    }
}
