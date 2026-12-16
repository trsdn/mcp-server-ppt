using PptMcp.CLI.Tests.Helpers;
using Xunit;

namespace PptMcp.CLI.Tests.Integration;

[Trait("Layer", "CLI")]
[Trait("Category", "Integration")]
[Trait("Feature", "Slide")]
[Trait("RequiresPowerPoint", "false")]
[Trait("Speed", "Fast")]
public sealed class DecisionCommandTests
{
    [Fact]
    public async Task DecisionCommands_PersistSettingsAtConfiguredPath()
    {
        var configPath = Path.Combine(AppContext.BaseDirectory, $"decision-config-{Guid.NewGuid():N}.json");
        var environment = new Dictionary<string, string>
        {
            ["PPTMCP_DECISION_CONFIG"] = configPath,
            ["PPTMCP_DECISIONS"] = "",
            ["PPTMCP_DECISION_ENDPOINT"] = "",
            ["PPTMCP_DECISION_FORMAT"] = "",
            ["PPTMCP_DECISION_MODEL"] = "",
            ["PPTMCP_DECISION_AUTH"] = "",
            ["PPTMCP_DECISION_ESCALATE"] = ""
        };

        try
        {
            var (setResult, setJson) = await CliProcessHelper.RunJsonAsync(
                $"decision set --endpoint {Quote("http://127.0.0.1:8123/x")} --format decisions --model test-model --auth none --escalate none",
                environmentVariables: environment);
            using (setJson)
            {
                Assert.Equal(0, setResult.ExitCode);
                Assert.Equal(Path.GetFullPath(configPath), setJson.RootElement.GetProperty("configPath").GetString());
                Assert.Equal("test-model", setJson.RootElement.GetProperty("model").GetString());
                Assert.True(setJson.RootElement.GetProperty("configExists").GetBoolean());
            }

            var (enableResult, enableJson) = await CliProcessHelper.RunJsonAsync(
                "decision enable", environmentVariables: environment);
            using (enableJson)
            {
                Assert.Equal(0, enableResult.ExitCode);
                Assert.True(enableJson.RootElement.GetProperty("enabled").GetBoolean());
                Assert.Equal("config", enableJson.RootElement.GetProperty("enabledSource").GetString());
            }

            var (statusResult, statusJson) = await CliProcessHelper.RunJsonAsync(
                "decision status", environmentVariables: environment);
            using (statusJson)
            {
                Assert.Equal(0, statusResult.ExitCode);
                Assert.True(statusJson.RootElement.GetProperty("enabled").GetBoolean());
            }

            var (disableResult, disableJson) = await CliProcessHelper.RunJsonAsync(
                "decision disable", environmentVariables: environment);
            using (disableJson)
            {
                Assert.Equal(0, disableResult.ExitCode);
                Assert.False(disableJson.RootElement.GetProperty("enabled").GetBoolean());
            }

            var (resetResult, resetJson) = await CliProcessHelper.RunJsonAsync(
                "decision reset", environmentVariables: environment);
            using (resetJson)
            {
                Assert.Equal(0, resetResult.ExitCode);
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
        }
    }

    private static string Quote(string value) =>
        $"\"{value.Replace("\\", "\\\\", StringComparison.Ordinal).Replace("\"", "\\\"", StringComparison.Ordinal)}\"";
}
