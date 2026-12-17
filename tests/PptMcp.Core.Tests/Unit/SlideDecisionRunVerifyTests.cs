using System.Text.Json;
using LocalDecisions;
using PptMcp.Core.Commands.Slide;
using PptMcp.Core.Models;
using Xunit;

namespace PptMcp.Core.Tests.Unit;

[Trait("Category", "Unit")]
[Trait("Layer", "Core")]
[Trait("Feature", "Slide")]
[Trait("RequiresPowerPoint", "false")]
[Trait("Speed", "Fast")]
[Collection(nameof(LocalDecisionPlanTests))]
public sealed class SlideDecisionRunVerifyTests
{
    [Fact]
    public async Task Run_ObservesTheDeckBeforeEveryStepAndExecutesWithTheStepArgs()
    {
        var deck = new List<SlideCommands.SlideCandidate>
        {
            new(1, 256, "Population trends"),
            new(2, 257, "Life expectancy at birth"),
            new(3, 258, "CO2 emissions per capita")
        };
        var actions = SlideCommands.DecisionActions();
        var delete = Array.IndexOf(actions, "slide.delete");
        var rename = Array.IndexOf(actions, "slide.set-name");
        var bodies = new List<string>();
        var executed = new List<(string Action, int Index, string Arguments)>();
        var steps = SlideCommands.ToRunSteps(SlideCommands.ParseSteps(
            """["remove the emissions slide", {"text":"rename the population slide","args":{"name":"Intro"}}]""",
            LocalDecision.MaxRunSteps)!);

        var result = await LocalDecisionPlanTests.WithEndpoint(body =>
        {
            bodies.Add(body);
            return bodies.Count == 1 ? Answer(2, 0.96, delete, 0.95) : Answer(0, 0.97, rename, 0.93);
        }, () =>
        {
            UseMissingConfig();
            return LocalDecision.RunAsync("Clean up the deck", "slide", steps,
                _ => Task.FromResult(SlideCommands.Observe(deck)),
                (step, target, action, _) => Task.FromResult<object?>(SlideCommands.ActOnSlide(step, target, action,
                    () => deck.Select(slide => slide.Id).ToArray(),
                    (slideAction, index, arguments) =>
                    {
                        executed.Add((slideAction, index, JsonSerializer.Serialize(arguments)));
                        if (slideAction == "slide.delete") deck.RemoveAt(index - 1);
                        return new OperationResult { Success = true };
                    })));
        });

        Assert.Equal("completed", result.Outcome);
        Assert.Equal(2, result.CompletedSteps);
        Assert.Equal(("slide.delete", 3, "{}"), executed[0]);
        Assert.Equal(("slide.set-name", 1, """{"name":"Intro"}"""), executed[1]);
        Assert.Contains("CO2 emissions per capita", bodies[0], StringComparison.Ordinal);
        Assert.DoesNotContain("CO2 emissions per capita", bodies[1], StringComparison.Ordinal);

        var slideRun = SlideCommands.ToSlideRunResult(result);
        Assert.True(slideRun.Success);
        Assert.Null(slideRun.ErrorMessage);
        Assert.Equal(DeletedThenRenamed, slideRun.Steps.Select(step => step.Target));
    }

    private static readonly string[] DeletedThenRenamed = ["258", "256"];

    [Fact]
    public void ActOnSlide_ReportsVanishedSlidesAsStaleAndRejectsInvalidStepArgs()
    {
        var executions = 0;
        Func<string, int, IReadOnlyDictionary<string, JsonElement>, ResultBase> execute = (_, _, _) =>
        {
            executions++;
            return new OperationResult { Success = false, ErrorMessage = "Slide is locked." };
        };

        Assert.Throws<StaleTargetException>(() => SlideCommands.ActOnSlide(
            new RunStepInput("delete the old slide"), "999", "slide.delete", () => [256, 257], execute));
        var missingName = Assert.Throws<ArgumentException>(() => SlideCommands.ActOnSlide(
            new RunStepInput("rename the slide"), "256", "slide.set-name", () => [256], execute));
        Assert.Contains("requires the plan step argument 'name'", missingName.Message, StringComparison.Ordinal);
        Assert.Equal(0, executions);

        var failed = Assert.Throws<InvalidOperationException>(() => SlideCommands.ActOnSlide(
            new RunStepInput("hide the slide"), "257", "slide.hide", () => [256, 257], execute));
        Assert.Equal("Slide is locked.", failed.Message);
        Assert.Equal(1, executions);
    }

    [Fact]
    public void ToSlideRunResult_FailsWithTheStoppingStepError()
    {
        var failed = SlideCommands.ToSlideRunResult(new RunResult("failed", "goal",
            [new RunStepResult(1, "hide the slide", "failed", "256", "Agenda", "slide.hide", 0.9, 0.9, "m") { Error = "Slide is locked." }], 0));
        var abstained = SlideCommands.ToSlideRunResult(new RunResult("abstained", "goal",
            [new RunStepResult(1, "do something", "abstained", null, null, null, 0.4, 0.3, "m")], 0));

        Assert.False(failed.Success);
        Assert.Equal("Slide is locked.", failed.ErrorMessage);
        Assert.False(abstained.Success);
        Assert.Equal("Run abstained at step 1.", abstained.ErrorMessage);
    }

    [Fact]
    public void Observation_UsesSlideIdsAndHeadingsWithoutDeckLevelOrDecisionActions()
    {
        SlideCommands.SlideCandidate[] deck = [new(1, 256, "Agenda"), new(2, 300, "Next steps")];

        var observation = SlideCommands.Observe(deck);

        Assert.Equal("Agenda", observation.Targets["256"]);
        Assert.Equal("Agenda\nNext steps", observation.Signature);
        Assert.Contains("slide.delete", observation.Actions);
        Assert.DoesNotContain(observation.Actions, action =>
            action is "slide.choose" or "slide.run" or "slide.verify" or "slide.list" or "slide.create" or "slide.summary");
        Assert.Equal("""[{"slideId":256,"slideIndex":1,"heading":"Agenda"},{"slideId":300,"slideIndex":2,"heading":"Next steps"}]""",
            SlideCommands.ObservedState(deck));
    }

    [Fact]
    public void ParseSteps_AllowsTwentyRunStepsButKeepsTheTenStepPlanLimit()
    {
        static string Steps(int count) => JsonSerializer.Serialize(Enumerable.Repeat("read a slide", count));

        Assert.Equal(20, SlideCommands.ParseSteps(Steps(20), LocalDecision.MaxRunSteps)!.Length);
        Assert.Throws<ArgumentException>(() => SlideCommands.ParseSteps(Steps(21), LocalDecision.MaxRunSteps));
        Assert.Throws<ArgumentException>(() => SlideCommands.ParseSteps(Steps(11)));
    }

    [Fact]
    public async Task Override_AppliesThePerCallModelOnlyInsideItsScope()
    {
        var models = new List<string?>();
        var verdicts = await LocalDecisionPlanTests.WithEndpoint(body =>
        {
            models.Add(JsonDocument.Parse(body).RootElement.GetProperty("model").GetString());
            return """{"answers":{"verified":{"noul":0.92}}}""";
        }, async () =>
        {
            UseMissingConfig();
            const string State = """[{"slideId":256,"slideIndex":1,"heading":"Agenda"}]""";
            VerifyResult scoped;
            using (LocalDecision.Override(model: "per-call-model", escalate: "none"))
            {
                scoped = await LocalDecision.VerifyAsync("The deck has an agenda slide", "presentation", State);
            }

            var unscoped = await LocalDecision.VerifyAsync("The deck has an agenda slide", "presentation", State);
            return (scoped, unscoped);
        });

        Assert.Equal("per-call-model", models[0]);
        Assert.NotEqual("per-call-model", models[1]);
        Assert.Equal(("verified", "per-call-model"), (verdicts.scoped.Outcome, verdicts.scoped.Model));
        Assert.Equal("verified", verdicts.unscoped.Outcome);
    }

    /// <summary>Keeps a saved user configuration from changing the endpoint format or model under test.</summary>
    private static void UseMissingConfig() =>
        Environment.SetEnvironmentVariable("PPTMCP_DECISION_CONFIG",
            Path.Combine(AppContext.BaseDirectory, $"missing-decision-{Guid.NewGuid():N}.json"));

    private static string Answer(int target, double targetScore, int action, double actionScore) =>
        JsonSerializer.Serialize(new
        {
            answers = new Dictionary<string, object>
            {
                ["q0"] = new { choice = $"c{target}", probabilities = new Dictionary<string, double> { [$"c{target}"] = targetScore } },
                ["q1"] = new { choice = $"c{action}", probabilities = new Dictionary<string, double> { [$"c{action}"] = actionScore } }
            }
        });
}
