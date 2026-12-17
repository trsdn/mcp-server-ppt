using System.Text.Json;
using PptMcp.CLI.Commands;
using Spectre.Console.Cli;
using Xunit;

namespace PptMcp.CLI.Tests.Unit;

[Collection(nameof(DecisionCommandUnitTests))]
[Trait("Layer", "CLI")]
[Trait("Category", "Unit")]
[Trait("Feature", "Slide")]
[Trait("RequiresPowerPoint", "false")]
[Trait("Speed", "Fast")]
public sealed class DecisionCommandUnitTests
{
    [Fact]
    public void Execute_PersistsSwitchAndEndpointSettingsToConfiguredFile()
    {
        var configPath = Path.Combine(AppContext.BaseDirectory, $"decision-command-{Guid.NewGuid():N}.json");
        var environmentNames = new[]
        {
            "PPTMCP_DECISION_CONFIG",
            "PPTMCP_DECISIONS",
            "PPTMCP_DECISION_ENDPOINT",
            "PPTMCP_DECISION_FORMAT",
            "PPTMCP_DECISION_MODEL",
            "PPTMCP_DECISION_AUTH",
            "PPTMCP_DECISION_ESCALATE"
        };
        var savedEnvironment = environmentNames.ToDictionary(name => name, Environment.GetEnvironmentVariable);
        foreach (var name in environmentNames)
        {
            Environment.SetEnvironmentVariable(name, name == "PPTMCP_DECISION_CONFIG" ? configPath : "");
        }

        try
        {
            var command = new DecisionCommand();
            var context = new CommandContext(
                Array.Empty<string>(),
                new EmptyRemainingArguments(),
                "decision",
                null);

            var (setExitCode, setJson) = Execute(command, context, new DecisionCommand.Settings
            {
                Action = "set",
                Endpoint = "http://127.0.0.1:8123/x",
                Format = "decisions",
                Model = "unit-test-model",
                Auth = "none",
                Escalate = "none"
            });
            using (setJson)
            {
                Assert.Equal(0, setExitCode);
                Assert.Equal(Path.GetFullPath(configPath), setJson.RootElement.GetProperty("configPath").GetString());
                Assert.Equal("unit-test-model", setJson.RootElement.GetProperty("model").GetString());
            }

            var (enableExitCode, enableJson) = Execute(command, context, new DecisionCommand.Settings { Action = "enable" });
            using (enableJson)
            {
                Assert.Equal(0, enableExitCode);
                Assert.True(enableJson.RootElement.GetProperty("enabled").GetBoolean());
                Assert.Equal("config", enableJson.RootElement.GetProperty("enabledSource").GetString());
            }

            var (resetExitCode, resetJson) = Execute(command, context, new DecisionCommand.Settings { Action = "reset" });
            using (resetJson)
            {
                Assert.Equal(0, resetExitCode);
                Assert.False(resetJson.RootElement.GetProperty("configExists").GetBoolean());
            }

            Assert.False(File.Exists(configPath));
        }
        finally
        {
            if (File.Exists(configPath))
            {
                File.Delete(configPath);
            }

            foreach (var (name, value) in savedEnvironment)
            {
                Environment.SetEnvironmentVariable(name, value);
            }
        }
    }

    [Fact]
    public void Execute_SetPersistsPresetAndAccount()
    {
        WithIsolatedSettings(configPath =>
        {
            var (exitCode, json) = Execute(new DecisionCommand(), Context(), new DecisionCommand.Settings
            {
                Action = "set",
                Preset = "luna",
                Account = "octo-cat"
            });
            using (json)
            {
                Assert.Equal(0, exitCode);
                Assert.Equal("decisions", json.RootElement.GetProperty("format").GetString());
                Assert.Equal("gh", json.RootElement.GetProperty("auth").GetString());
                Assert.Equal("octo-cat", json.RootElement.GetProperty("account").GetString());
            }

            using var saved = JsonDocument.Parse(File.ReadAllText(configPath));
            Assert.Equal("octo-cat", saved.RootElement.GetProperty("account").GetString());
        });
    }

    [Fact]
    public void Execute_SetWithoutOptionsPrintsUsageAndNeverWrites()
    {
        WithIsolatedSettings(configPath =>
        {
            var (exitCode, json) = Execute(new DecisionCommand(), Context(), new DecisionCommand.Settings { Action = "set" });
            using (json)
            {
                Assert.Equal(1, exitCode);
                Assert.False(json.RootElement.GetProperty("success").GetBoolean());
                Assert.Contains("--preset ms11|luna", json.RootElement.GetProperty("usage").GetString(), StringComparison.Ordinal);
                Assert.Contains("--account", json.RootElement.GetProperty("usage").GetString(), StringComparison.Ordinal);
            }

            Assert.False(File.Exists(configPath));
        });
    }

    private static readonly string[] EnvironmentNames =
    [
        "PPTMCP_DECISION_CONFIG",
        "PPTMCP_DECISIONS",
        "PPTMCP_DECISION_ENDPOINT",
        "PPTMCP_DECISION_FORMAT",
        "PPTMCP_DECISION_MODEL",
        "PPTMCP_DECISION_AUTH",
        "PPTMCP_DECISION_ACCOUNT",
        "PPTMCP_DECISION_ESCALATE"
    ];

    /// <summary>Runs with a fresh config path and no decision environment overrides, restoring both afterwards.</summary>
    internal static void WithIsolatedSettings(Action<string> test, IReadOnlyDictionary<string, string>? environment = null)
    {
        var configPath = Path.Combine(AppContext.BaseDirectory, $"decision-command-{Guid.NewGuid():N}.json");
        var savedEnvironment = EnvironmentNames.ToDictionary(name => name, Environment.GetEnvironmentVariable);
        foreach (var name in EnvironmentNames)
        {
            Environment.SetEnvironmentVariable(name, name == "PPTMCP_DECISION_CONFIG" ? configPath
                : environment?.GetValueOrDefault(name) ?? "");
        }

        try
        {
            test(configPath);
        }
        finally
        {
            if (File.Exists(configPath))
            {
                File.Delete(configPath);
            }

            foreach (var (name, value) in savedEnvironment)
            {
                Environment.SetEnvironmentVariable(name, value);
            }
        }
    }

    private static CommandContext Context() =>
        new(Array.Empty<string>(), new EmptyRemainingArguments(), "decision", null);

    private static (int ExitCode, JsonDocument Json) Execute(
        DecisionCommand command,
        CommandContext context,
        DecisionCommand.Settings settings)
    {
        var originalOutput = Console.Out;
        using var output = new StringWriter();
        try
        {
            Console.SetOut(output);
            var exitCode = command.Execute(context, settings, CancellationToken.None);
            return (exitCode, JsonDocument.Parse(output.ToString()));
        }
        finally
        {
            Console.SetOut(originalOutput);
        }
    }

    private sealed class EmptyRemainingArguments : IRemainingArguments
    {
        private static readonly ILookup<string, string?> EmptyLookup =
            Array.Empty<string>().ToLookup(static _ => string.Empty, static _ => (string?)null);

        public ILookup<string, string?> Parsed { get; } = EmptyLookup;
        public IReadOnlyList<string> Raw { get; } = Array.Empty<string>();
    }
}

[CollectionDefinition(nameof(DecisionCommandUnitTests), DisableParallelization = true)]
public sealed class DecisionCommandUnitTestGroup;
