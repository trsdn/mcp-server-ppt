using PptMcp.Core.Commands.Slide;
using PptMcp.Core.Models;
using Xunit;

namespace PptMcp.Core.Tests.Unit;

[Trait("Category", "Unit")]
[Trait("Layer", "Core")]
[Trait("Feature", "Slide")]
[Trait("RequiresPowerPoint", "false")]
[Trait("Speed", "Fast")]
public sealed class SlidePlanExecutionTests
{
    private static readonly int[] FirstStep = [1];
    private static readonly int[] BothSteps = [1, 2];

    [Fact]
    public void ExecuteSelectedPlanSteps_ValidatesEverySelectedStepBeforeExecuting()
    {
        var validated = new List<int>();
        var executed = new List<int>();
        SlidePlanStep[] steps =
        [
            new() { Step = 1, Text = "delete a slide", Outcome = "selected", SlideId = 256, Action = "slide.delete" },
            new() { Step = 2, Text = "rename the summary", Outcome = "selected", SlideId = 257, Action = "slide.set-name" }
        ];

        var result = SlideCommands.ExecuteSelectedPlanSteps(
            steps,
            "selected",
            step =>
            {
                validated.Add(step.Step);
                if (step.Step == 2)
                    throw new ArgumentException("Action 'slide.set-name' requires the plan step argument 'name'.");
                return step.Step;
            },
            (step, _) =>
            {
                executed.Add(step.Step);
                return new SlideCommands.SlidePlanStepExecution(1, new OperationResult { Success = true });
            });

        Assert.Equal(BothSteps, validated);
        Assert.Empty(executed);
        Assert.All(result, step => Assert.False(step.Executed));
        Assert.Null(result[0].Error);
        Assert.Contains("requires the plan step argument 'name'", result[1].Error, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("abstained")]
    [InlineData("none")]
    public void ExecuteSelectedPlanSteps_RequiresEveryStepToBeResolvedBeforeExecuting(string unresolvedOutcome)
    {
        var validated = new List<int>();
        var executed = new List<int>();
        SlidePlanStep[] steps =
        {
            new() { Step = 1, Text = "remove a slide", Outcome = "selected", SlideId = 256, Action = "slide.delete" },
            new() { Step = 2, Text = "possibly rename a slide", Outcome = unresolvedOutcome }
        };

        var result = SlideCommands.ExecuteSelectedPlanSteps(
            steps,
            "partial",
            step =>
            {
                validated.Add(step.Step);
                return step.Step;
            },
            (step, _) =>
            {
                executed.Add(step.Step);
                return new SlideCommands.SlidePlanStepExecution(1, new OperationResult { Success = true });
            });

        Assert.Equal(FirstStep, validated);
        Assert.Empty(executed);
        Assert.All(result, step => Assert.False(step.Executed));
        Assert.Contains("Plan execution needs every step resolved; step 2", result[1].Error, StringComparison.Ordinal);
    }

    [Fact]
    public void ExecuteSelectedPlanSteps_StopsAtFirstFailure()
    {
        var invoked = new List<int>();
        SlidePlanStep[] steps =
        [
            new() { Step = 1, Text = "first", Outcome = "selected" },
            new() { Step = 2, Text = "second", Outcome = "selected" }
        ];

        var executed = SlideCommands.ExecuteSelectedPlanSteps(
            steps,
            "selected",
            step => step.Step,
            (step, _) =>
            {
                invoked.Add(step.Step);
                throw new InvalidOperationException("Action failed.");
            });

        Assert.Equal(FirstStep, invoked);
        Assert.False(executed[0].Executed);
        Assert.Equal("Action failed.", executed[0].Error);
        Assert.False(executed[1].Executed);
        Assert.Null(executed[1].Error);
    }

    [Fact]
    public void ResolveSlideIndexById_UsesCurrentOrderAfterAnEarlierDelete()
    {
        var currentSlideIds = new[] { 256, 258, 259 };

        Assert.Equal(2, SlideCommands.ResolveSlideIndexById(258, currentSlideIds));
    }

    [Fact]
    public void ParseSteps_RejectsUnknownArgumentsBeforeDecisionRequest()
    {
        var exception = Assert.Throws<ArgumentException>(() =>
            SlideCommands.ParseSteps("""[{"text":"Move the slide","args":{"newIndex":3}}]"""));

        Assert.Contains("Unknown plan step argument 'newIndex'", exception.Message, StringComparison.Ordinal);
    }
}
