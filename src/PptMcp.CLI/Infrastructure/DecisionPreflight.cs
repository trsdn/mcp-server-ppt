using System.Text.Json;
using LocalDecisions;
using PptMcp.Generated;

namespace PptMcp.CLI.Infrastructure;

/// <summary>
/// CLI-side check for the decision commands (slide choose, run, verify) before a daemon is contacted:
/// the caller can opt out even when a previously enabled service is still running.
/// </summary>
internal static class DecisionPreflight
{
    private static readonly HashSet<string> DecisionCommands = new(StringComparer.OrdinalIgnoreCase)
    {
        ServiceRegistry.Slide.ChooseCommand,
        ServiceRegistry.Slide.RunCommand,
        ServiceRegistry.Slide.VerifyCommand
    };

    public static bool Applies(string? command) => command is not null && DecisionCommands.Contains(command);

    /// <summary>Applies the request's model/account/escalate overrides and checks the switch and cloud consent.</summary>
    public static void Check(JsonElement? args)
    {
        var parameters = args is { ValueKind: JsonValueKind.Object } value ? value : default;
        using var scope = LocalDecision.Override(Text(parameters, "model"), Text(parameters, "account"), Text(parameters, "escalate"));
        LocalDecision.EnsureEnabled(parameters.ValueKind == JsonValueKind.Object
            && parameters.TryGetProperty("allowCloud", out var consent) && consent.ValueKind == JsonValueKind.True);
    }

    private static string? Text(JsonElement parameters, string name) =>
        parameters.ValueKind == JsonValueKind.Object && parameters.TryGetProperty(name, out var value)
            && value.ValueKind == JsonValueKind.String
            ? value.GetString()
            : null;
}
