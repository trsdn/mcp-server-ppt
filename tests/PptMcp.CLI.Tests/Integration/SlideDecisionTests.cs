using PptMcp.CLI.Tests.Helpers;
using Xunit;

namespace PptMcp.CLI.Tests.Integration;

[Trait("Layer", "CLI")]
[Trait("Category", "Integration")]
[Trait("Feature", "Slide")]
[Trait("RequiresPowerPoint", "false")]
[Trait("Speed", "Fast")]
public sealed class SlideDecisionTests
{
    [Theory]
    [InlineData("off", "PPTMCP_DECISIONS")]
    [InlineData("on", "cloud consent")]
    public async Task Choose_RequiresOptInAndConsentBeforeSessionLookup(string enabled, string expected)
    {
        var environment = new Dictionary<string, string>
        {
            ["PPTMCP_DECISIONS"] = enabled,
            ["PPTMCP_DECISION_ENDPOINT"] = "https://invalid.example/model",
            ["PPTMCP_DECISION_AUTH"] = "none"
        };
        var (result, json) = await CliProcessHelper.RunJsonAsync(
            "slide choose -s missing --goal \"Read the title slide\"", environmentVariables: environment);
        using (json)
        {
            Assert.NotEqual(0, result.ExitCode);
            Assert.False(json.RootElement.GetProperty("success").GetBoolean());
            Assert.Contains(expected, json.RootElement.GetProperty("error").GetString(), StringComparison.Ordinal);
        }
    }
}
