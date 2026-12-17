using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Text.Json;
using LocalDecisions;
using Xunit;

namespace PptMcp.Core.Tests.Unit;

[Trait("Category", "Unit")]
[Trait("Layer", "Core")]
[Trait("Feature", "Slide")]
[Trait("RequiresPowerPoint", "false")]
[Trait("Speed", "Fast")]
[Collection(nameof(LocalDecisionPlanTests))]
public sealed class LocalDecisionPlanTests
{
    private static readonly Dictionary<string, string> Slides = new()
    {
        ["256"] = "Population trends",
        ["257"] = "Life expectancy at birth",
        ["258"] = "CO2 emissions per capita"
    };

    private static readonly string[] Actions = ["slide.duplicate", "slide.delete", "slide.read"];
    private static readonly string[] SettingNames =
        ["PPTMCP_DECISIONS", "PPTMCP_DECISION_ENDPOINT", "PPTMCP_DECISION_AUTH", "PPTMCP_DECISION_ESCALATE", "PPTMCP_DECISION_CONFIG"];

    [Fact]
    public async Task ChoosePlan_ResolvesEveryStepInOneRequestAndAbstainsPerStep()
    {
        JsonElement? request = null;
        var requests = 0;
        var plan = await WithEndpoint(body =>
        {
            requests++;
            request = JsonDocument.Parse(body).RootElement.Clone();
            return """
                {"answers":{
                  "q0":{"choice":"c1","probabilities":{"c1":0.97}},
                  "q1":{"choice":"c0","probabilities":{"c0":0.91}},
                  "q2":{"choice":"c2","probabilities":{"c2":0.62}},
                  "q3":{"choice":"c1","probabilities":{"c1":0.95}}}}
                """;
        }, () => LocalDecision.ChoosePlanAsync("Clean up the deck", "slide", Slides, Actions,
            ["copy the life expectancy slide", "remove the emissions slide"]));

        Assert.Equal(1, requests);
        Assert.Equal(4, request!.Value.GetProperty("questions").EnumerateObject().Count());
        Assert.Contains("2. remove the emissions slide", request.Value.GetProperty("state").GetString(), StringComparison.Ordinal);
        Assert.Equal("partial", plan.Outcome);
        Assert.Equal(("selected", "257", "slide.duplicate"), (plan.Steps[0].Outcome, plan.Steps[0].Target, plan.Steps[0].Action));
        Assert.Equal("abstained", plan.Steps[1].Outcome);
        Assert.Null(plan.Steps[1].Target);
        Assert.Null(plan.Steps[1].Action);
        Assert.Equal(0.62, plan.Steps[1].TargetConfidence);
    }

    [Fact]
    public async Task ChoosePlan_SendsActionDescriptionsButReturnsCommandNames()
    {
        string? body = null;
        var plan = await WithEndpoint(request =>
        {
            body = request;
            return """{"answers":{"q0":{"choice":"c0","probabilities":{"c0":0.9}},"q1":{"choice":"c1","probabilities":{"c1":0.9}}}}""";
        }, () => LocalDecision.ChoosePlanAsync("goal", "slide", Slides, Actions, ["drop the population slide"],
            actionDescriptions: new Dictionary<string, string> { ["slide.delete"] = "remove a slide from the deck" }));

        Assert.Contains("slide.delete: remove a slide from the deck", body, StringComparison.Ordinal);
        Assert.Equal(("256", "slide.delete"), (plan.Steps[0].Target, plan.Steps[0].Action));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(11)]
    public async Task ChoosePlan_RejectsInvalidStepCountsBeforeAnyRequest(int count)
    {
        var requests = 0;
        await Assert.ThrowsAsync<ArgumentException>(() => WithEndpoint(_ =>
        {
            requests++;
            return "{}";
        }, () => LocalDecision.ChoosePlanAsync("goal", "slide", Slides, Actions,
            Enumerable.Repeat("read a slide", count).ToArray())));
        Assert.Equal(0, requests);
    }

    [Fact]
    public async Task ChoosePlan_ReasksOnlyAbstainedStepsWithTheEscalationModel()
    {
        var bodies = new List<JsonElement>();
        var plan = await WithEndpoint(body =>
        {
            var request = JsonDocument.Parse(body).RootElement.Clone();
            bodies.Add(request);
            return request.GetProperty("model").GetString() == "slow-model"
                ? """{"answers":{"q0":{"choice":"c2","probabilities":{"c2":0.93}},"q1":{"choice":"c1","probabilities":{"c1":0.9}}}}"""
                : """
                  {"answers":{
                    "q0":{"choice":"c1","probabilities":{"c1":0.97}},
                    "q1":{"choice":"c0","probabilities":{"c0":0.91}},
                    "q2":{"choice":"c2","probabilities":{"c2":0.55}},
                    "q3":{"choice":"c1","probabilities":{"c1":0.95}}},
                   "usage":{"input_tokens":100,"output_tokens":4}}
                  """;
        }, () =>
        {
            Environment.SetEnvironmentVariable("PPTMCP_DECISION_ESCALATE", "slow-model");
            return LocalDecision.ChoosePlanAsync("Clean up", "slide", Slides, Actions,
                ["copy the life expectancy slide", "remove the emissions slide"]);
        });

        Assert.Equal(2, bodies.Count);
        Assert.Equal(2, bodies[1].GetProperty("questions").EnumerateObject().Count());
        Assert.Contains("1. remove the emissions slide", bodies[1].GetProperty("state").GetString(), StringComparison.Ordinal);
        Assert.Equal("selected", plan.Outcome);
        Assert.Equal(1, plan.Escalations);
        Assert.Equal(("258", "slide.delete", "slow-model"), (plan.Steps[1].Target, plan.Steps[1].Action, plan.Steps[1].Model));
        Assert.Equal(100, plan.InputTokens);
    }

    [Fact]
    public async Task PersistedSwitch_EnablesDecisionsAndEnvironmentStillOverrides()
    {
        var config = Path.Combine(Path.GetTempPath(), $"pptmcp-decision-{Guid.NewGuid():N}.json");
        await WithEndpoint(_ => "{}", () =>
        {
            Environment.SetEnvironmentVariable("PPTMCP_DECISION_CONFIG", config);
            Environment.SetEnvironmentVariable("PPTMCP_DECISIONS", null);
            try
            {
                Assert.Throws<InvalidOperationException>(() => LocalDecision.EnsureEnabled(false));
                LocalDecision.SetEnabled(true);
                LocalDecision.EnsureEnabled(false);
                Assert.Equal("config", JsonSerializer.SerializeToElement(LocalDecision.Status()).GetProperty("enabledSource").GetString());
                Environment.SetEnvironmentVariable("PPTMCP_DECISIONS", "off");
                Assert.Throws<InvalidOperationException>(() => LocalDecision.EnsureEnabled(false));
            }
            finally
            {
                File.Delete(config);
            }

            return Task.FromResult(0);
        });
    }

    internal static async Task<T> WithEndpoint<T>(Func<string, string> respond, Func<Task<T>> run)
    {
        var port = FreePort();
        using var listener = new HttpListener();
        listener.Prefixes.Add($"http://127.0.0.1:{port}/");
        listener.Start();
        var serving = Task.Run(async () =>
        {
            while (listener.IsListening)
            {
                HttpListenerContext context;
                try
                {
                    context = await listener.GetContextAsync();
                }
                // Stop can race the IsListening check; GetContextAsync then throws InvalidOperationException.
                catch (Exception ex) when (ex is HttpListenerException or ObjectDisposedException || !listener.IsListening)
                {
                    return;
                }

                using var reader = new StreamReader(context.Request.InputStream, Encoding.UTF8);
                var reply = Encoding.UTF8.GetBytes(respond(await reader.ReadToEndAsync()));
                context.Response.ContentType = "application/json";
                await context.Response.OutputStream.WriteAsync(reply);
                context.Response.Close();
            }
        });

        var saved = SettingNames.ToDictionary(name => name, Environment.GetEnvironmentVariable);
        Environment.SetEnvironmentVariable("PPTMCP_DECISIONS", "on");
        Environment.SetEnvironmentVariable("PPTMCP_DECISION_ENDPOINT", $"http://127.0.0.1:{port}/decide");
        Environment.SetEnvironmentVariable("PPTMCP_DECISION_AUTH", "none");
        try
        {
            return await run();
        }
        finally
        {
            foreach (var (name, value) in saved) Environment.SetEnvironmentVariable(name, value);
            listener.Stop();
            await serving;
        }
    }

    private static int FreePort()
    {
        using var socket = new TcpListener(IPAddress.Loopback, 0);
        socket.Start();
        return ((IPEndPoint)socket.LocalEndpoint).Port;
    }
}

/// <summary>Decision settings are process environment variables, so these tests must not overlap.</summary>
[CollectionDefinition(nameof(LocalDecisionPlanTests), DisableParallelization = true)]
public sealed class LocalDecisionPlanGroup;
