using System.Text.Json;
using PptMcp.CLI.Commands;
using PptMcp.CLI.Infrastructure;
using PptMcp.Generated;
using Spectre.Console.Cli;
using Xunit;

namespace PptMcp.CLI.Tests.Unit;

[Collection(nameof(DecisionCommandUnitTests))]
[Trait("Layer", "CLI")]
[Trait("Category", "Unit")]
[Trait("Feature", "Slide")]
[Trait("RequiresPowerPoint", "false")]
[Trait("Speed", "Fast")]
public sealed class DecisionActionCommandTests
{
    private static readonly string[] TwoSteps = ["drop the old slide", "rename the agenda"];

    [Theory]
    [InlineData(new[] { "--allow-cloud" }, true)]
    [InlineData(new[] { "--allow-cloud", "true" }, true)]
    [InlineData(new[] { "--allow-cloud", "false" }, false)]
    [InlineData(new string[0], false)]
    public void TopLevelCommands_AcceptAllowCloudAsFlagOrValue(string[] consent, bool expected)
    {
        var run = Parse<DecisionRunCommand.Settings>(
            ["run", "-s", "s1", "--goal", "Clean up", .. consent, "--step", "drop the old slide", "--step", "rename the agenda",
                "--model", "luna", "--account", "octo-cat", "--escalate", "none"]);
        var verify = Parse<DecisionVerifyCommand.Settings>(["run", "-s", "s1", "--expect", "Has an agenda", .. consent]);
        var choose = Parse<DecisionChooseCommand.Settings>(["run", "-s", "s1", "--goal", "Agenda", .. consent, "--execute"]);

        Assert.Equal(expected, run.AllowCloud);
        Assert.Equal(TwoSteps, run.Step);
        Assert.Equal(("s1", "luna", "octo-cat", "none"), (run.SessionId, run.Model, run.Account, run.Escalate));
        Assert.Equal(expected, verify.AllowCloud);
        Assert.Equal("Has an agenda", verify.Expect);
        Assert.Equal(expected, choose.AllowCloud);
        Assert.True(choose.Execute);
    }

    [Fact]
    public void BuildSteps_AppendsRepeatedStepsAfterInlineFileOrStdinJson()
    {
        var file = Path.Combine(AppContext.BaseDirectory, $"steps-{Guid.NewGuid():N}.json");
        File.WriteAllText(file, """[{"text":"rename the agenda","args":{"name":"Agenda"}}]""");
        try
        {
            Assert.Equal("""["move it",{"text":"rename the agenda","args":{"name":"Agenda"}},"hide the backup slide"]""",
                DecisionRunCommand.BuildSteps(["hide the backup slide"],
                    """["move it",{"text":"rename the agenda","args":{"name":"Agenda"}}]""", Unused));
            Assert.Equal("""[{"text":"rename the agenda","args":{"name":"Agenda"}}]""",
                DecisionRunCommand.BuildSteps(null, file, Unused));
            Assert.Equal("""["from stdin","last"]""",
                DecisionRunCommand.BuildSteps(["last"], "-", () => new StringReader("""["from stdin"]""")));
            Assert.Equal("""["only"]""", DecisionRunCommand.BuildSteps(["only"], null, Unused));
        }
        finally
        {
            File.Delete(file);
        }

        Assert.Throws<ArgumentException>(() => DecisionRunCommand.BuildSteps(null, null, Unused));
        Assert.Throws<ArgumentException>(() => DecisionRunCommand.BuildSteps(null, "{\"text\":\"x\"}", Unused));
        Assert.Throws<ArgumentException>(() => DecisionRunCommand.BuildSteps(null, "missing-steps.json", Unused));
        Assert.Throws<ArgumentException>(() => DecisionRunCommand.BuildSteps(null, "[not json", Unused));

        static TextReader Unused() => throw new InvalidOperationException("stdin must not be read");
    }

    [Fact]
    public void StepsJsonFromStdinSurvivesTheArgumentParser()
    {
        var run = Parse<DecisionRunCommand.Settings>(DecisionRunCommand.NormalizeStdinArguments(
            ["run", "-s", "s1", "--goal", "Clean up", "--steps-json", "-", "--threshold", "0.8"]));

        Assert.Equal("-", run.StepsJson);
        Assert.Equal(0.8, run.Threshold);
        Assert.Equal(["run", "--steps-json", "plan.json"],
            DecisionRunCommand.NormalizeStdinArguments(["run", "--steps-json", "plan.json"]));
    }

    [Theory]
    [InlineData("choose")]
    [InlineData("run")]
    [InlineData("verify")]
    public void RouteCliArgs_ForwardsPerCallOverrides(string action)
    {
        var (command, args) = ServiceRegistry.Slide.RouteCliArgs(action, goal: "Clean up", steps: "[\"drop it\"]",
            expectation: "Has an agenda", allowCloud: true, model: "luna", account: "octo-cat", escalate: "none");
        var json = JsonSerializer.SerializeToElement(args);

        Assert.Equal($"slide.{action}", command);
        Assert.True(DecisionPreflight.Applies(command));
        Assert.Equal("luna", json.GetProperty("model").GetString());
        Assert.Equal("octo-cat", json.GetProperty("account").GetString());
        Assert.Equal("none", json.GetProperty("escalate").GetString());
    }

    [Fact]
    public void Preflight_AppliesTheModelOverrideBeforeTheCloudConsentCheck()
    {
        DecisionCommandUnitTests.WithIsolatedSettings(_ =>
        {
            DecisionPreflight.Check(JsonSerializer.SerializeToElement(new { goal = "x", allowCloud = false }));
            var cloud = Assert.Throws<InvalidOperationException>(() =>
                DecisionPreflight.Check(JsonSerializer.SerializeToElement(new { goal = "x", allowCloud = false, model = "ms11" })));
            Assert.Contains("cloud consent", cloud.Message, StringComparison.Ordinal);
            DecisionPreflight.Check(JsonSerializer.SerializeToElement(new { goal = "x", allowCloud = true, model = "ms11" }));
            Assert.False(DecisionPreflight.Applies("slide.list"));
        }, new Dictionary<string, string>
        {
            ["PPTMCP_DECISIONS"] = "on",
            ["PPTMCP_DECISION_ENDPOINT"] = "http://127.0.0.1:9/decide",
            ["PPTMCP_DECISION_AUTH"] = "none"
        });
    }

    private static TSettings Parse<TSettings>(string[] args)
        where TSettings : CommandSettings
    {
        Probe<TSettings>.Captured = null;
        var app = new CommandApp();
        app.Configure(config =>
        {
            config.PropagateExceptions();
            config.AddCommand<Probe<TSettings>>("run");
        });
        Assert.Equal(0, app.Run(args));
        return Probe<TSettings>.Captured!;
    }

    private sealed class Probe<TSettings> : Command<TSettings>
        where TSettings : CommandSettings
    {
        public static TSettings? Captured { get; set; }

        public override int Execute(CommandContext context, TSettings settings, CancellationToken cancellationToken)
        {
            Captured = settings;
            return 0;
        }
    }
}
