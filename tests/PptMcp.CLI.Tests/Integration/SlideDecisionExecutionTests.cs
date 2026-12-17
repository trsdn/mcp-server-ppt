using System.Net;
using System.Net.Sockets;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using PptMcp.CLI.Tests.Helpers;
using Xunit;

namespace PptMcp.CLI.Tests.Integration;

[Collection("Service")]
[Trait("Layer", "CLI")]
[Trait("Category", "Integration")]
[Trait("Feature", "Slide")]
[Trait("RequiresPowerPoint", "true")]
[Trait("Speed", "Slow")]
public sealed class SlideDecisionExecutionTests
{
    [PowerPointFact]
    public async Task Choose_ExecutesSelectedStepsAndResolvesIdsAfterDelete()
    {
        var environmentNames = new[]
        {
            "PPTMCP_DECISIONS",
            "PPTMCP_DECISION_ENDPOINT",
            "PPTMCP_DECISION_FORMAT",
            "PPTMCP_DECISION_MODEL",
            "PPTMCP_DECISION_AUTH",
            "PPTMCP_DECISION_ESCALATE",
            "PPTMCP_DECISION_CONFIG"
        };
        var savedEnvironment = environmentNames.ToDictionary(name => name, Environment.GetEnvironmentVariable);
        var port = GetFreePort();
        using var listener = new HttpListener();
        listener.Prefixes.Add($"http://127.0.0.1:{port}/");
        listener.Start();
        var endpointTask = RespondToDecisionRequestsAsync(listener);
        var environment = new Dictionary<string, string>
        {
            ["PPTMCP_DECISIONS"] = "on",
            ["PPTMCP_DECISION_ENDPOINT"] = $"http://127.0.0.1:{port}/x",
            ["PPTMCP_DECISION_FORMAT"] = "systemone",
            ["PPTMCP_DECISION_MODEL"] = "integration-test-model",
            ["PPTMCP_DECISION_AUTH"] = "none",
            ["PPTMCP_DECISION_ESCALATE"] = "none",
            ["PPTMCP_DECISION_CONFIG"] = ""
        };
        foreach (var (name, value) in environment)
        {
            Environment.SetEnvironmentVariable(name, value);
        }

        var filePath = Path.Combine(AppContext.BaseDirectory, $"slide-decision-{Guid.NewGuid():N}.pptx");
        string? sessionId = null;
        try
        {
            var (createResult, createJson) = await CliProcessHelper.RunJsonAsync(
                $"session create {Quote(filePath)}", environmentVariables: environment);
            using (createJson)
            {
                Assert.Equal(0, createResult.ExitCode);
                Assert.True(createJson.RootElement.GetProperty("success").GetBoolean());
                sessionId = createJson.RootElement.GetProperty("sessionId").GetString();
            }

            var (listResult, listJson) = await CliProcessHelper.RunJsonAsync(
                $"slide list --session {sessionId}", environmentVariables: environment);
            using (listJson)
            {
                Assert.Equal(0, listResult.ExitCode);
                var slideCount = listJson.RootElement.GetProperty("slides").GetArrayLength();
                while (slideCount++ < 3)
                {
                    var (addResult, addJson) = await CliProcessHelper.RunJsonAsync(
                        $"slide create --session {sessionId} --position 0 --layout-name Blank",
                        environmentVariables: environment);
                    using (addJson)
                    {
                        Assert.Equal(0, addResult.ExitCode);
                    }
                }
            }

            var titles = new[] { "Keep Summary", "Remove Obsolete", "Rename Notes" };
            for (var index = 0; index < titles.Length; index++)
            {
                var (renameResult, renameJson) = await CliProcessHelper.RunJsonAsync(
                    $"slide set-name --session {sessionId} --slide-index {index + 1} --name {Quote(titles[index])}",
                    environmentVariables: environment);
                using (renameJson)
                {
                    Assert.Equal(0, renameResult.ExitCode);
                    Assert.True(renameJson.RootElement.GetProperty("success").GetBoolean());
                }

                var (titleResult, titleJson) = await CliProcessHelper.RunJsonAsync(
                    $"shape add-textbox --session {sessionId} --slide-index {index + 1} --left 48 --top 48 --width 500 --height 64 --text {Quote(titles[index])}",
                    environmentVariables: environment);
                using (titleJson)
                {
                    Assert.Equal(0, titleResult.ExitCode);
                    Assert.True(titleJson.RootElement.GetProperty("success").GetBoolean());
                }
            }

            const string goal = "Clean up the selected slides";
            const string steps = """[{"text":"Remove the obsolete slide"},{"text":"Rename the notes slide","args":{"name":"Key Notes"}}]""";
            var (chooseResult, chooseJson) = await CliProcessHelper.RunJsonAsync(
                $"slide choose --session {sessionId} --goal {Quote(goal)} --steps {Quote(steps)} --execute true",
                timeoutMs: 60000,
                environmentVariables: environment);
            using (chooseJson)
            {
                Assert.Equal(0, chooseResult.ExitCode);
                Assert.True(chooseJson.RootElement.GetProperty("success").GetBoolean());
                var plan = chooseJson.RootElement.GetProperty("plan");
                var planSteps = plan.GetProperty("steps").EnumerateArray().ToArray();
                Assert.Equal(2, planSteps.Length);
                Assert.Equal(0, plan.GetProperty("escalations").GetInt32());
                Assert.Equal(12, plan.GetProperty("inputTokens").GetInt32());
                Assert.Equal(5, plan.GetProperty("outputTokens").GetInt32());
                Assert.All(planSteps, step => Assert.Equal("selected", step.GetProperty("outcome").GetString()));
                Assert.All(planSteps, step => Assert.Equal("integration-test-model", step.GetProperty("model").GetString()));
                Assert.True(planSteps[0].GetProperty("executed").GetBoolean());
                Assert.True(planSteps[1].GetProperty("executed").GetBoolean());
                Assert.Equal(2, planSteps[1].GetProperty("executedSlideIndex").GetInt32());
                Assert.True(planSteps[0].GetProperty("result").GetProperty("success").GetBoolean());
                Assert.True(planSteps[1].GetProperty("result").GetProperty("success").GetBoolean());
            }

            const string singleGoal = "Read the Rename Notes slide";
            var (singleResult, singleJson) = await CliProcessHelper.RunJsonAsync(
                $"slide choose --session {sessionId} --goal {Quote(singleGoal)}",
                environmentVariables: environment);
            using (singleJson)
            {
                Assert.Equal(0, singleResult.ExitCode);
                var decision = singleJson.RootElement.GetProperty("decision");
                Assert.False(decision.GetProperty("escalated").GetBoolean());
                Assert.Equal(21, decision.GetProperty("inputTokens").GetInt32());
                Assert.Equal(7, decision.GetProperty("outputTokens").GetInt32());
                Assert.Equal("integration-test-model", decision.GetProperty("model").GetString());
            }

            const string selectedStepsWithoutArguments = """["Remove the summary slide","Rename the notes slide"]""";
            var (validationResult, validationJson) = await CliProcessHelper.RunJsonAsync(
                $"slide choose --session {sessionId} --goal {Quote("Validate selected steps")} --steps {Quote(selectedStepsWithoutArguments)} --execute true",
                environmentVariables: environment);
            using (validationJson)
            {
                Assert.Equal(0, validationResult.ExitCode);
                Assert.False(validationJson.RootElement.GetProperty("success").GetBoolean());
                var validationSteps = validationJson.RootElement.GetProperty("plan").GetProperty("steps").EnumerateArray().ToArray();
                Assert.All(validationSteps, step => Assert.False(step.GetProperty("executed").GetBoolean()));
                Assert.Contains("requires the plan step argument 'name'", validationSteps[1].GetProperty("error").GetString(), StringComparison.Ordinal);
            }

            const string partiallyResolvedSteps = """["Remove the summary slide","Read the notes slide"]""";
            var (partialResult, partialJson) = await CliProcessHelper.RunJsonAsync(
                $"slide choose --session {sessionId} --goal {Quote("Remove the summary and read the notes")} --steps {Quote(partiallyResolvedSteps)} --execute true",
                environmentVariables: environment);
            using (partialJson)
            {
                Assert.Equal(0, partialResult.ExitCode);
                Assert.False(partialJson.RootElement.GetProperty("success").GetBoolean());
                Assert.Contains(
                    "Plan execution needs every step resolved; step 2 abstained",
                    partialJson.RootElement.GetProperty("errorMessage").GetString(),
                    StringComparison.Ordinal);
                var partialSteps = partialJson.RootElement.GetProperty("plan").GetProperty("steps").EnumerateArray().ToArray();
                Assert.All(partialSteps, step => Assert.False(step.GetProperty("executed").GetBoolean()));
            }

            var modelRequests = await endpointTask;
            var planState = modelRequests[0].GetProperty("state").GetString();
            Assert.DoesNotContain("Key Notes", planState, StringComparison.Ordinal);
            Assert.DoesNotContain("args", planState, StringComparison.Ordinal);
            Assert.Equal(singleGoal, modelRequests[1].GetProperty("state").GetString());

            var (verifyResult, verifyJson) = await CliProcessHelper.RunJsonAsync(
                $"slide list --session {sessionId}", environmentVariables: environment);
            using (verifyJson)
            {
                Assert.Equal(0, verifyResult.ExitCode);
                var remainingNames = verifyJson.RootElement.GetProperty("slides")
                    .EnumerateArray()
                    .Select(slide => slide.GetProperty("name").GetString())
                    .ToArray();
                Assert.DoesNotContain("Remove Obsolete", remainingNames);
                Assert.Contains("Keep Summary", remainingNames);
                Assert.Contains("Key Notes", remainingNames);
                Assert.DoesNotContain("Rename Notes", remainingNames);
            }
        }
        finally
        {
            try
            {
                listener.Stop();
                try
                {
                    await endpointTask;
                }
                catch (Exception ex) when (ex is HttpListenerException or ObjectDisposedException or OperationCanceledException)
                {
                }
            }
            finally
            {
                try
                {
                    if (!string.IsNullOrWhiteSpace(sessionId))
                    {
                        await CliProcessHelper.RunAsync(
                            $"session close --session {sessionId} --save false",
                            environmentVariables: environment);
                    }
                }
                finally
                {
                    try
                    {
                        if (File.Exists(filePath))
                        {
                            File.Delete(filePath);
                        }
                    }
                    finally
                    {
                        foreach (var (name, value) in savedEnvironment)
                        {
                            Environment.SetEnvironmentVariable(name, value);
                        }
                    }
                }
            }
        }
    }

    [PowerPointFact]
    public async Task Choose_DecisionErrorInServiceKeepsTheSession()
    {
        // The CLI process has decisions on, the service process off: the service rejects the call with a message
        // that mentions "process". That must not be mistaken for a dead PowerPoint process.
        var saved = Environment.GetEnvironmentVariable("PPTMCP_DECISIONS");
        Environment.SetEnvironmentVariable("PPTMCP_DECISIONS", "off");
        var environment = new Dictionary<string, string>
        {
            ["PPTMCP_DECISIONS"] = "on",
            ["PPTMCP_DECISION_ENDPOINT"] = "http://127.0.0.1:9/x",
            ["PPTMCP_DECISION_AUTH"] = "none"
        };
        var filePath = Path.Combine(AppContext.BaseDirectory, $"slide-decision-off-{Guid.NewGuid():N}.pptx");
        string? sessionId = null;
        try
        {
            var (createResult, createJson) = await CliProcessHelper.RunJsonAsync(
                $"session create {Quote(filePath)}", environmentVariables: environment);
            using (createJson)
            {
                Assert.Equal(0, createResult.ExitCode);
                sessionId = createJson.RootElement.GetProperty("sessionId").GetString();
            }

            var (_, chooseJson) = await CliProcessHelper.RunJsonAsync(
                $"slide choose --session {sessionId} --goal {Quote("Read the first slide")}", environmentVariables: environment);
            using (chooseJson)
            {
                Assert.False(chooseJson.RootElement.GetProperty("success").GetBoolean());
                Assert.Contains("Decisions are off", chooseJson.RootElement.GetProperty("error").GetString(), StringComparison.Ordinal);
            }

            var (listResult, listJson) = await CliProcessHelper.RunJsonAsync(
                $"slide list --session {sessionId}", environmentVariables: environment);
            using (listJson)
            {
                Assert.Equal(0, listResult.ExitCode);
                Assert.True(listJson.RootElement.GetProperty("success").GetBoolean());
            }
        }
        finally
        {
            if (!string.IsNullOrWhiteSpace(sessionId))
            {
                await CliProcessHelper.RunAsync($"session close --session {sessionId} --save false", environmentVariables: environment);
            }

            if (File.Exists(filePath))
            {
                File.Delete(filePath);
            }

            Environment.SetEnvironmentVariable("PPTMCP_DECISIONS", saved);
        }
    }

    private static async Task<JsonElement[]> RespondToDecisionRequestsAsync(HttpListener listener)
    {
        var requests = new List<JsonElement>();
        for (var requestIndex = 0; requestIndex < 4; requestIndex++)
        {
            HttpListenerContext context;
            try
            {
                context = await listener.GetContextAsync();
            }
            // Stop can race this call; GetContextAsync then throws InvalidOperationException.
            catch (Exception ex) when (ex is HttpListenerException or ObjectDisposedException || !listener.IsListening)
            {
                return requests.ToArray();
            }

            using var reader = new StreamReader(context.Request.InputStream, Encoding.UTF8);
            using var request = JsonDocument.Parse(await reader.ReadToEndAsync());
            requests.Add(request.RootElement.Clone());

            var questions = request.RootElement.GetProperty("questions");
            object response;
            if (questions.TryGetProperty("q2", out _))
            {
                var firstTarget = FindChoice(questions.GetProperty("q0").GetProperty("criteria"),
                    requestIndex == 0 ? "Remove Obsolete" : "Keep Summary");
                var firstAction = FindChoice(questions.GetProperty("q1").GetProperty("criteria"), "slide.delete");
                var secondTarget = FindChoice(questions.GetProperty("q2").GetProperty("criteria"), "Rename Notes");
                var secondAction = FindChoice(
                    questions.GetProperty("q3").GetProperty("criteria"),
                    requestIndex == 3 ? "slide.read" : "slide.set-name");
                var answers = new Dictionary<string, object>
                {
                    ["q0"] = Answer(firstTarget),
                    ["q1"] = Answer(firstAction),
                    ["q2"] = Answer(secondTarget, requestIndex == 3 ? 0.2 : 0.99),
                    ["q3"] = Answer(secondAction, requestIndex == 3 ? 0.2 : 0.99)
                };
                response = new { answers, usage = new { input_tokens = 12, output_tokens = 5 } };
            }
            else if (requestIndex == 1)
            {
                var target = FindChoice(questions.GetProperty("q0").GetProperty("criteria"), "Rename Notes");
                var action = FindChoice(questions.GetProperty("q1").GetProperty("criteria"), "slide.read");
                response = new
                {
                    answers = new Dictionary<string, object>
                    {
                        ["q0"] = Answer(target),
                        ["q1"] = Answer(action)
                    },
                    usage = new { input_tokens = 21, output_tokens = 7 }
                };
            }
            else
            {
                throw new InvalidOperationException("The decision endpoint received an unexpected single-step request.");
            }

            var bytes = Encoding.UTF8.GetBytes(JsonSerializer.Serialize(response));
            context.Response.ContentType = "application/json";
            context.Response.ContentLength64 = bytes.Length;
            await context.Response.OutputStream.WriteAsync(bytes);
            context.Response.Close();
        }

        return requests.ToArray();
    }

    private static string FindChoice(JsonElement criteria, string match)
    {
        foreach (var choice in criteria.EnumerateObject())
        {
            if (choice.Value.GetString()?.Contains(match, StringComparison.OrdinalIgnoreCase) == true)
            {
                return choice.Name;
            }
        }

        throw new InvalidOperationException($"Decision request did not contain a choice matching '{match}'.");
    }

    private static object Answer(string choice, double probability = 0.99) => new
    {
        choice,
        probabilities = new Dictionary<string, double> { [choice] = probability }
    };

    private static int GetFreePort()
    {
        using var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        return ((IPEndPoint)listener.LocalEndpoint).Port;
    }

    private static string Quote(string value) =>
        $"\"{value.Replace("\\", "\\\\", StringComparison.Ordinal).Replace("\"", "\\\"", StringComparison.Ordinal)}\"";

    private sealed class PowerPointFactAttribute : FactAttribute
    {
        public PowerPointFactAttribute()
        {
            if (!OperatingSystem.IsWindows())
            {
                Skip = "PowerPoint integration tests require Windows.";
                return;
            }

            try
            {
                if (Type.GetTypeFromProgID("PowerPoint.Application", throwOnError: false) is null)
                {
                    Skip = "Microsoft PowerPoint is not installed.";
                }
            }
            catch (Exception ex) when (ex is COMException or PlatformNotSupportedException)
            {
                Skip = "Microsoft PowerPoint is not available.";
            }
        }
    }
}
