using System.Diagnostics;
using System.Globalization;
using System.Text.Json;
using LocalDecisions;
using PptMcp.ComInterop;
using PptMcp.ComInterop.Session;
using PptMcp.Core.Models;

namespace PptMcp.Core.Commands.Slide;

public class SlideCommands : ISlideCommands
{
    private static readonly HashSet<string> SupportedStepArguments = new(StringComparer.Ordinal)
    {
        "name", "newPosition", "layoutName", "count", "searchText", "replaceText", "destinationPath", "display"
    };

    // Without these the decision model confuses copy with duplicate and misses "export a picture" (measured).
    private static readonly Dictionary<string, string> ActionDescriptions = new(StringComparer.Ordinal)
    {
        ["slide.copy"] = "copy a slide to the clipboard or into another presentation",
        ["slide.duplicate"] = "make a copy of a slide in the same presentation, right after it",
        ["slide.get-thumbnail"] = "export a picture (image file) of a slide",
        ["slide.move"] = "move a slide to another position",
        ["slide.read"] = "read a slide's content",
        ["slide.set-name"] = "rename a slide",
        ["slide.hide"] = "hide a slide in the slide show",
        ["slide.unhide"] = "show a hidden slide again",
        ["slide.delete"] = "remove a slide"
    };

    public SlideChoiceResult Choose(IPptBatch batch, string goal, bool allowCloud = false, double threshold = 0.75, string? steps = null, bool execute = false)
    {
        LocalDecision.EnsureEnabled(allowCloud);
        ArgumentException.ThrowIfNullOrWhiteSpace(goal);
        var plan = ParseSteps(steps);
        if (execute && plan is null)
            throw new ArgumentException("The execute option requires plan mode: provide one or more steps.", nameof(execute));

        var timer = Stopwatch.StartNew();
        var candidates = batch.Execute((ctx, ct) =>
        {
            var result = new List<(int Index, int Id, string Heading)>();
            dynamic slides = ctx.Presentation.Slides;
            try
            {
                int count = slides.Count;
                if (count > 50)
                    throw new ArgumentException("Slide choice supports up to 50 slides. No partial deck was sent.");
                for (int i = 1; i <= count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    dynamic slide = slides.Item(i);
                    try
                    {
                        string heading = ReadHeading(slide);
                        if (!string.IsNullOrWhiteSpace(heading))
                            result.Add((i, (int)slide.SlideID, heading[..Math.Min(heading.Length, 180)]));
                    }
                    finally
                    {
                        ComUtilities.Release(ref slide!);
                    }
                }

                return result;
            }
            finally
            {
                ComUtilities.Release(ref slides!);
            }
        });
        timer.Stop();

        // The network call must not hold the PowerPoint STA. Never use a model-supplied index.
        var targets = candidates.ToDictionary(c => c.Id.ToString(CultureInfo.InvariantCulture), c => c.Heading);
        var actions = Generated.ServiceRegistry.Slide.ValidActions
            .Where(a => a is not ("list" or "create" or "summary" or "choose"))
            .Select(a => "slide." + a).ToArray();
        if (plan is not null)
        {
            var resolved = LocalDecision.ChoosePlanAsync(goal, "slide", targets, actions,
                    plan.Select(step => step.Text).ToArray(), allowCloud, threshold, ActionDescriptions)
                .GetAwaiter().GetResult();

            var candidatesById = candidates.ToDictionary(
                candidate => candidate.Id.ToString(CultureInfo.InvariantCulture),
                StringComparer.Ordinal);
            var planSteps = resolved.Steps.Select(step =>
            {
                (int Index, int Id, string Heading) match = default;
                if (step.Target is not null && !candidatesById.TryGetValue(step.Target, out match))
                    throw new InvalidOperationException($"Decision returned unknown slide ID '{step.Target}'.");

                return new SlidePlanStep
                {
                    Step = step.Step,
                    Text = step.Text,
                    Outcome = step.Outcome,
                    SlideIndex = step.Target is null ? null : match.Index,
                    SlideId = step.Target is null ? null : match.Id,
                    Action = step.Action,
                    Model = step.Model,
                    TargetConfidence = step.TargetConfidence,
                    ActionConfidence = step.ActionConfidence
                };
            }).ToArray();

            if (execute)
            {
                planSteps = ExecuteSelectedPlanSteps(
                    planSteps,
                    resolved.Outcome,
                    step =>
                    {
                        if (step.Action is null)
                            throw new InvalidOperationException("The selected step has no action.");
                        var stepArguments = ValidateActionArguments(step.Action, plan[step.Step - 1].Arguments);
                        if (step.SlideId is null)
                            throw new InvalidOperationException("The selected step has no slide ID.");
                        return stepArguments;
                    },
                    (step, stepArguments) =>
                    {
                        var slideId = step.SlideId!.Value;
                        var currentIndex = ResolveCurrentSlideIndex(batch, slideId);
                        var result = ExecutePlannedAction(batch, step.Action!, currentIndex, stepArguments);
                        return new SlidePlanStepExecution(currentIndex, result);
                    }).ToArray();
            }

            var failedStep = planSteps.FirstOrDefault(step => step.Error is not null);
            var incompletePlanError = planSteps.FirstOrDefault(step =>
                step.Error?.StartsWith("Plan execution needs every step resolved;", StringComparison.Ordinal) == true)?.Error;
            return new SlideChoiceResult
            {
                Success = failedStep is null,
                ErrorMessage = incompletePlanError ?? failedStep?.Error,
                Plan = new SlidePlanResult
                {
                    Outcome = resolved.Outcome,
                    Model = resolved.Model,
                    DecisionMs = resolved.DecisionMs,
                    Escalations = resolved.Escalations,
                    InputTokens = resolved.InputTokens,
                    OutputTokens = resolved.OutputTokens,
                    Steps = planSteps
                },
                SearchMs = timer.ElapsedMilliseconds
            };
        }

        var decision = LocalDecision.ChooseAsync(goal, "slide", targets, actions, allowCloud, threshold, ActionDescriptions)
            .GetAwaiter().GetResult();
        var selected = candidates.SingleOrDefault(c => c.Id.ToString(CultureInfo.InvariantCulture) == decision.Target);
        return new SlideChoiceResult
        {
            Success = true,
            Decision = decision,
            SlideIndex = decision.Target is null ? null : selected.Index,
            SlideId = decision.Target is null ? null : selected.Id,
            SearchMs = timer.ElapsedMilliseconds
        };
    }

    internal static PlanStepInput[]? ParseSteps(string? steps)
    {
        if (string.IsNullOrWhiteSpace(steps)) return null;
        JsonDocument document;
        try
        {
            document = JsonDocument.Parse(steps);
        }
        catch (System.Text.Json.JsonException ex)
        {
            throw new ArgumentException("steps must be a JSON array of strings or objects with text and args.", nameof(steps), ex);
        }

        using var parsedDocument = document;
        if (document.RootElement.ValueKind != JsonValueKind.Array)
            throw new ArgumentException("steps must be a JSON array of strings or objects with text and args.", nameof(steps));

        var parsed = new List<PlanStepInput>();
        foreach (var item in document.RootElement.EnumerateArray())
        {
            string? text = null;
            var arguments = new Dictionary<string, JsonElement>(StringComparer.Ordinal);
            if (item.ValueKind == JsonValueKind.String)
            {
                text = item.GetString();
            }
            else if (item.ValueKind == JsonValueKind.Object)
            {
                var propertiesSeen = new HashSet<string>(StringComparer.Ordinal);
                foreach (var property in item.EnumerateObject())
                {
                    if (!propertiesSeen.Add(property.Name))
                        throw new ArgumentException($"Plan step property '{property.Name}' is specified more than once.", nameof(steps));

                    switch (property.Name)
                    {
                        case "text" when property.Value.ValueKind == JsonValueKind.String:
                            text = property.Value.GetString();
                            break;
                        case "args" when property.Value.ValueKind == JsonValueKind.Object:
                            ParseStepArguments(property.Value, arguments);
                            break;
                        case "text":
                            throw new ArgumentException("Each step's text property must be a string.", nameof(steps));
                        case "args":
                            throw new ArgumentException("Each step's args property must be an object.", nameof(steps));
                        default:
                            throw new ArgumentException($"Unknown plan step property '{property.Name}'. Use only text and args.", nameof(steps));
                    }
                }
            }
            else
            {
                throw new ArgumentException("Each plan step must be a string or an object with text and args.", nameof(steps));
            }

            if (string.IsNullOrWhiteSpace(text) || text.Length > 200)
                throw new ArgumentException($"Each step's text must contain 1-200 characters.", nameof(steps));
            parsed.Add(new PlanStepInput(text, arguments));
        }

        if (parsed.Count is < 1 or > LocalDecision.MaxPlanSteps)
            throw new ArgumentException($"steps must contain 1-{LocalDecision.MaxPlanSteps} entries of 1-200 characters.", nameof(steps));
        return parsed.ToArray();
    }

    private static void ParseStepArguments(JsonElement args, IDictionary<string, JsonElement> target)
    {
        foreach (var property in args.EnumerateObject())
        {
            if (!SupportedStepArguments.Contains(property.Name))
                throw new ArgumentException($"Unknown plan step argument '{property.Name}'.", nameof(args));
            if (!target.TryAdd(property.Name, property.Value.Clone()))
                throw new ArgumentException($"Plan step argument '{property.Name}' is specified more than once.", nameof(args));

            var valid = property.Name switch
            {
                "name" or "layoutName" or "searchText" or "replaceText" or "destinationPath" =>
                    property.Value.ValueKind == JsonValueKind.String && !string.IsNullOrWhiteSpace(property.Value.GetString()),
                "newPosition" or "count" =>
                    property.Value.ValueKind == JsonValueKind.Number && property.Value.TryGetInt32(out _),
                "display" => property.Value.ValueKind is JsonValueKind.True or JsonValueKind.False,
                _ => false
            };
            if (!valid)
                throw new ArgumentException($"Plan step argument '{property.Name}' has the wrong JSON type or an empty value.", nameof(args));
        }
    }

    private static IReadOnlyDictionary<string, JsonElement> ValidateActionArguments(
        string action,
        IReadOnlyDictionary<string, JsonElement> arguments)
    {
        string[] required = action switch
        {
            "slide.read" or "slide.duplicate" or "slide.delete" or "slide.hide" or "slide.unhide" or "slide.copy" => [],
            "slide.move" => ["newPosition"],
            "slide.apply-layout" => ["layoutName"],
            "slide.set-name" => ["name"],
            "slide.clone-with-replace" => ["count", "searchText", "replaceText"],
            "slide.get-thumbnail" => ["destinationPath"],
            "slide.set-display-master" => ["display"],
            _ => throw new ArgumentException($"Action '{action}' cannot be executed from a slide plan.", nameof(action))
        };

        var allowed = new HashSet<string>(required, StringComparer.Ordinal);
        var extra = arguments.Keys.FirstOrDefault(name => !allowed.Contains(name));
        if (extra is not null)
            throw new ArgumentException($"Argument '{extra}' does not apply to action '{action}'.", nameof(arguments));

        var missing = required.FirstOrDefault(name => !arguments.ContainsKey(name));
        if (missing is not null)
            throw new ArgumentException($"Action '{action}' requires the plan step argument '{missing}'.", nameof(arguments));

        return arguments;
    }

    private ResultBase ExecutePlannedAction(
        IPptBatch batch,
        string action,
        int slideIndex,
        IReadOnlyDictionary<string, JsonElement> arguments)
    {
        static string StringArgument(IReadOnlyDictionary<string, JsonElement> args, string name) =>
            args[name].GetString()!;
        static int IntArgument(IReadOnlyDictionary<string, JsonElement> args, string name) =>
            args[name].GetInt32();

        return action switch
        {
            "slide.read" => Read(batch, slideIndex),
            "slide.duplicate" => Duplicate(batch, slideIndex),
            "slide.move" => Move(batch, slideIndex, IntArgument(arguments, "newPosition")),
            "slide.delete" => Delete(batch, slideIndex),
            "slide.apply-layout" => ApplyLayout(batch, slideIndex, StringArgument(arguments, "layoutName")),
            "slide.set-name" => SetName(batch, slideIndex, StringArgument(arguments, "name")),
            "slide.clone-with-replace" => CloneWithReplace(batch, slideIndex, IntArgument(arguments, "count"),
                StringArgument(arguments, "searchText"), StringArgument(arguments, "replaceText")),
            "slide.hide" => Hide(batch, slideIndex),
            "slide.unhide" => Unhide(batch, slideIndex),
            "slide.get-thumbnail" => GetThumbnail(batch, slideIndex, StringArgument(arguments, "destinationPath")),
            "slide.set-display-master" => SetDisplayMaster(batch, slideIndex, arguments["display"].GetBoolean()),
            "slide.copy" => CopyToClipboard(batch, slideIndex),
            _ => throw new ArgumentException($"Action '{action}' cannot be executed from a slide plan.", nameof(action))
        };
    }

    private static int ResolveCurrentSlideIndex(IPptBatch batch, int slideId) =>
        batch.Execute((ctx, ct) =>
        {
            dynamic slides = ctx.Presentation.Slides;
            try
            {
                var ids = new int[(int)slides.Count];
                for (var index = 1; index <= ids.Length; index++)
                {
                    ct.ThrowIfCancellationRequested();
                    dynamic slide = slides.Item(index);
                    try
                    {
                        ids[index - 1] = (int)slide.SlideID;
                    }
                    finally
                    {
                        ComUtilities.Release(ref slide!);
                    }
                }

                return ResolveSlideIndexById(slideId, ids);
            }
            finally
            {
                ComUtilities.Release(ref slides!);
            }
        });

    internal static int ResolveSlideIndexById(int slideId, IReadOnlyList<int> currentSlideIds)
    {
        for (var index = 0; index < currentSlideIds.Count; index++)
        {
            if (currentSlideIds[index] == slideId)
                return index + 1;
        }

        throw new InvalidOperationException($"Slide ID {slideId} no longer exists in this presentation.");
    }

    internal static IReadOnlyList<SlidePlanStep> ExecuteSelectedPlanSteps<TActionArguments>(
        IReadOnlyList<SlidePlanStep> steps,
        string planOutcome,
        Func<SlidePlanStep, TActionArguments> validate,
        Func<SlidePlanStep, TActionArguments, SlidePlanStepExecution> execute)
    {
        var validatedArguments = new Dictionary<int, TActionArguments>();
        var validationErrors = new Dictionary<int, string>();
        foreach (var step in steps.Where(step => string.Equals(step.Outcome, "selected", StringComparison.Ordinal)))
        {
            try
            {
                validatedArguments.Add(step.Step, validate(step));
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                validationErrors[step.Step] = ex.Message;
            }
        }

        var unresolvedStep = steps.FirstOrDefault(step =>
            !string.Equals(step.Outcome, "selected", StringComparison.Ordinal));
        if (unresolvedStep is null && !string.Equals(planOutcome, "selected", StringComparison.Ordinal))
            unresolvedStep = steps.Count > 0 ? steps[0] : null;

        string? unresolvedError = null;
        if (unresolvedStep is not null)
        {
            var state = string.Equals(unresolvedStep.Outcome, "abstained", StringComparison.Ordinal)
                ? "abstained"
                : "unresolved";
            unresolvedError = $"Plan execution needs every step resolved; step {unresolvedStep.Step} {state}.";
        }

        if (validationErrors.Count > 0 || unresolvedError is not null)
        {
            return steps.Select(step =>
            {
                if (validationErrors.TryGetValue(step.Step, out var validationError))
                    return CopyStep(step, error: validationError);
                return unresolvedStep?.Step == step.Step
                    ? CopyStep(step, error: unresolvedError)
                    : step;
            }).ToArray();
        }

        var results = new List<SlidePlanStep>(steps.Count);
        var stopped = false;
        foreach (var step in steps)
        {
            if (stopped)
            {
                results.Add(step);
                continue;
            }

            try
            {
                var execution = execute(step, validatedArguments[step.Step]);
                if (execution.Result is ResultBase { Success: false } failedResult)
                {
                    results.Add(CopyStep(step, executed: true, execution.SlideIndex, execution.Result,
                        failedResult.ErrorMessage ?? "The slide action returned success=false."));
                    stopped = true;
                }
                else
                {
                    results.Add(CopyStep(step, executed: true, execution.SlideIndex, execution.Result));
                }
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                results.Add(CopyStep(step, error: ex.Message));
                stopped = true;
            }
        }

        return results;
    }

    private static SlidePlanStep CopyStep(
        SlidePlanStep step,
        bool executed = false,
        int? executedSlideIndex = null,
        ResultBase? result = null,
        string? error = null) =>
        new()
        {
            Step = step.Step,
            Text = step.Text,
            Outcome = step.Outcome,
            SlideIndex = step.SlideIndex,
            SlideId = step.SlideId,
            Action = step.Action,
            Model = step.Model,
            TargetConfidence = step.TargetConfidence,
            ActionConfidence = step.ActionConfidence,
            Executed = executed,
            ExecutedSlideIndex = executedSlideIndex,
            Result = result,
            Error = error
        };

    internal sealed record PlanStepInput(string Text, IReadOnlyDictionary<string, JsonElement> Arguments);
    internal sealed record SlidePlanStepExecution(int SlideIndex, ResultBase Result);

    private static string ReadHeading(dynamic slide)
    {
        dynamic shapes = slide.Shapes;
        try
        {
            if ((int)shapes.HasTitle != 0)
            {
                dynamic title = shapes.Title;
                try
                {
                    string? text = ComUtilities.GetShapeText(title);
                    if (!string.IsNullOrWhiteSpace(text)) return text.Trim();
                }
                finally
                {
                    ComUtilities.Release(ref title!);
                }
            }

            // Designer decks often use a text box rather than a title placeholder.
            int count = shapes.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic shape = shapes.Item(i);
                try
                {
                    if ((int)shape.Visible == 0 || (int)shape.HasTextFrame == 0) continue;
                    string? text = ComUtilities.GetShapeText(shape);
                    if (!string.IsNullOrWhiteSpace(text)) return text.Trim();
                }
                finally
                {
                    ComUtilities.Release(ref shape!);
                }
            }

            return (string)slide.Name;
        }
        finally
        {
            ComUtilities.Release(ref shapes!);
        }
    }

    /// <summary>
    /// Populates the descriptive fields of <paramref name="info"/> from a slide.
    /// </summary>
    /// <remarks>
    /// Every COM hop is bound to a local and released in a <c>finally</c> block.
    /// The previous inline form - <c>slide.Design.SlideMaster.Name</c> and, worse,
    /// <c>slide.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text</c> -
    /// materialised proxies that were never assigned to anything, so
    /// <see cref="ComUtilities.Release"/> could not be called on them even in
    /// principle. On a 40-slide deck a single <c>slide list</c> abandoned several
    /// hundred RCWs, each holding the out-of-process PowerPoint server alive until
    /// a finalizer happened to run.
    ///
    /// Layout and master names are NOT wrapped in a catch: every slide has both, so
    /// a failure there is a real fault and must surface (Rule 22). Notes and
    /// animations are genuinely optional - a slide need not have a notes placeholder
    /// or a timeline - and are the "optional property access" case Rule 1b permits.
    /// </remarks>
    private static void PopulateSlideMetadata(dynamic slide, SlideInfo info)
    {
        info.SlideNumber = (int)slide.SlideNumber;
        // SlideID is a value, not a COM proxy - cast before ToString so the inline-chain
        // gate is not left with a false positive it cannot distinguish from a real hop.
        info.SlideId = ((int)slide.SlideID).ToString(System.Globalization.CultureInfo.InvariantCulture);
        info.Name = slide.Name?.ToString();

        dynamic? shapes = null;
        try
        {
            shapes = slide.Shapes;
            info.ShapeCount = (int)shapes.Count;
        }
        finally
        {
            if (shapes != null) { ComUtilities.Release(ref shapes!); }
        }

        dynamic? customLayout = null;
        try
        {
            customLayout = slide.CustomLayout;
            info.LayoutName = customLayout.Name?.ToString() ?? string.Empty;
        }
        finally
        {
            if (customLayout != null) { ComUtilities.Release(ref customLayout!); }
        }

        dynamic? design = null;
        dynamic? slideMaster = null;
        try
        {
            design = slide.Design;
            slideMaster = design.SlideMaster;
            info.MasterName = slideMaster.Name?.ToString() ?? string.Empty;
        }
        finally
        {
            if (slideMaster != null) { ComUtilities.Release(ref slideMaster!); }
            if (design != null) { ComUtilities.Release(ref design!); }
        }

        info.HasNotes = ReadHasNotes(slide);
        info.HasAnimations = ReadHasAnimations(slide);
    }

    /// <summary>
    /// Returns whether the slide's notes placeholder contains text.
    /// </summary>
    /// <remarks>
    /// A slide need not have a notes placeholder at index 2, so the lookup is
    /// allowed to fail. The catch is scoped to the optional access itself rather
    /// than wrapped around the whole chain, and the six intermediate proxies are
    /// released in reverse order regardless of outcome.
    /// </remarks>
    private static bool ReadHasNotes(dynamic slide)
    {
        dynamic? notesPage = null;
        dynamic? shapes = null;
        dynamic? placeholders = null;
        dynamic? placeholder = null;
        dynamic? textFrame = null;
        dynamic? textRange = null;
        try
        {
            notesPage = slide.NotesPage;
            shapes = notesPage.Shapes;
            placeholders = shapes.Placeholders;

            if ((int)placeholders.Count < 2)
            {
                return false;
            }

            placeholder = placeholders.Item(2);
            textFrame = placeholder.TextFrame;
            textRange = textFrame.TextRange;

            string? text = textRange.Text?.ToString();
            return !string.IsNullOrEmpty(text);
        }
        finally
        {
            if (textRange != null) { ComUtilities.Release(ref textRange!); }
            if (textFrame != null) { ComUtilities.Release(ref textFrame!); }
            if (placeholder != null) { ComUtilities.Release(ref placeholder!); }
            if (placeholders != null) { ComUtilities.Release(ref placeholders!); }
            if (shapes != null) { ComUtilities.Release(ref shapes!); }
            if (notesPage != null) { ComUtilities.Release(ref notesPage!); }
        }
    }

    /// <summary>
    /// Returns whether the slide has any entries in its main animation sequence.
    /// </summary>
    private static bool ReadHasAnimations(dynamic slide)
    {
        dynamic? timeLine = null;
        dynamic? mainSequence = null;
        try
        {
            timeLine = slide.TimeLine;
            mainSequence = timeLine.MainSequence;
            return (int)mainSequence.Count > 0;
        }
        finally
        {
            if (mainSequence != null) { ComUtilities.Release(ref mainSequence!); }
            if (timeLine != null) { ComUtilities.Release(ref timeLine!); }
        }
    }

    public SlideListResult List(IPptBatch batch)
    {
        return batch.Execute((ctx, ct) =>
        {
            var result = new SlideListResult { Success = true, FilePath = ctx.PresentationPath };
            dynamic pres = ctx.Presentation;
            dynamic slides = pres.Slides;
            try
            {
                int count = (int)slides.Count;

                for (int i = 1; i <= count; i++)
                {
                    dynamic slide = slides.Item(i);
                    try
                    {
                        var info = new SlideInfo { SlideIndex = i };
                        PopulateSlideMetadata(slide, info);
                        result.Slides.Add(info);
                    }
                    finally
                    {
                        ComUtilities.Release(ref slide!);
                    }
                }

                return result;
            }
            finally
            {
                ComUtilities.Release(ref slides!);
            }
        });
    }

    public SlideDetailResult Read(IPptBatch batch, int slideIndex)
    {
        return batch.Execute((ctx, ct) =>
        {
            dynamic pres = ctx.Presentation;
            dynamic slides = pres.Slides;
            dynamic slide = slides.Item(slideIndex);
            try
            {
                var info = new SlideInfo { SlideIndex = slideIndex };
                PopulateSlideMetadata(slide, info);

                var result = new SlideDetailResult
                {
                    Success = true,
                    FilePath = ctx.PresentationPath,
                    Slide = info
                };

                dynamic? shapes = null;
                try
                {
                    shapes = slide.Shapes;
                    int shapeCount = (int)shapes.Count;
                    for (int i = 1; i <= shapeCount; i++)
                    {
                        dynamic shape = shapes.Item(i);
                        try
                        {
                            result.Shapes.Add(ShapeHelpers.ReadShapeInfo(shape));
                        }
                        finally
                        {
                            ComUtilities.Release(ref shape!);
                        }
                    }
                }
                finally
                {
                    // Previously released after the loop rather than in a finally, so
                    // any shape that failed to read leaked the Shapes collection too.
                    if (shapes != null) { ComUtilities.Release(ref shapes!); }
                }

                return result;
            }
            finally
            {
                ComUtilities.Release(ref slide!);
                ComUtilities.Release(ref slides!);
            }
        });
    }

    public OperationResult Create(IPptBatch batch, int position, string layoutName)
    {
        return batch.Execute((ctx, ct) =>
        {
            dynamic pres = ctx.Presentation;
            dynamic slides = pres.Slides;
            int slideCount = (int)slides.Count;

            // Find the layout by name
            dynamic? layout = FindLayout(pres, layoutName);
            if (layout == null)
                throw new ArgumentException(BuildLayoutNotFoundMessage(pres, layoutName));

            try
            {
                int insertAt = position <= 0 ? slideCount + 1 : position;
                dynamic newSlide = slides.AddSlide(insertAt, layout);
                int newIndex = (int)newSlide.SlideIndex;
                ComUtilities.Release(ref newSlide!);
                ComUtilities.Release(ref slides!);

                return new OperationResult
                {
                    Success = true,
                    Action = "create",
                    Message = $"Created slide at position {newIndex}",
                    FilePath = ctx.PresentationPath
                };
            }
            finally
            {
                ComUtilities.Release(ref layout!);
            }
        });
    }

    public OperationResult Duplicate(IPptBatch batch, int slideIndex)
    {
        return batch.Execute((ctx, ct) =>
        {
            dynamic pres = ctx.Presentation;
            dynamic slides = pres.Slides;
            dynamic slide = slides.Item(slideIndex);
            try
            {
                dynamic duplicated = slide.Duplicate();
                // Duplicate returns a SlideRange; get first item
                dynamic newSlide = duplicated.Item(1);
                int newIndex = (int)newSlide.SlideIndex;
                ComUtilities.Release(ref newSlide!);
                ComUtilities.Release(ref duplicated!);

                return new OperationResult
                {
                    Success = true,
                    Action = "duplicate",
                    Message = $"Duplicated slide {slideIndex} → new slide at position {newIndex}",
                    FilePath = ctx.PresentationPath
                };
            }
            finally
            {
                ComUtilities.Release(ref slide!);
                ComUtilities.Release(ref slides!);
            }
        });
    }

    public OperationResult Move(IPptBatch batch, int slideIndex, int newPosition)
    {
        return batch.Execute((ctx, ct) =>
        {
            dynamic pres = ctx.Presentation;
            dynamic slides = pres.Slides;
            dynamic slide = slides.Item(slideIndex);
            try
            {
                slide.MoveTo(newPosition);
                return new OperationResult
                {
                    Success = true,
                    Action = "move",
                    Message = $"Moved slide from position {slideIndex} to {newPosition}",
                    FilePath = ctx.PresentationPath
                };
            }
            finally
            {
                ComUtilities.Release(ref slide!);
                ComUtilities.Release(ref slides!);
            }
        });
    }

    public OperationResult Delete(IPptBatch batch, int slideIndex)
    {
        return batch.Execute((ctx, ct) =>
        {
            dynamic pres = ctx.Presentation;
            dynamic slides = pres.Slides;
            dynamic slide = slides.Item(slideIndex);
            try
            {
                slide.Delete();
                return new OperationResult
                {
                    Success = true,
                    Action = "delete",
                    Message = $"Deleted slide at position {slideIndex}",
                    FilePath = ctx.PresentationPath
                };
            }
            finally
            {
                ComUtilities.Release(ref slide!);
                ComUtilities.Release(ref slides!);
            }
        });
    }

    public OperationResult ApplyLayout(IPptBatch batch, int slideIndex, string layoutName)
    {
        return batch.Execute((ctx, ct) =>
        {
            dynamic pres = ctx.Presentation;
            dynamic slides = pres.Slides;
            dynamic slide = slides.Item(slideIndex);
            dynamic? layout = FindLayout(pres, layoutName);

            if (layout == null)
                throw new ArgumentException(BuildLayoutNotFoundMessage(pres, layoutName));

            try
            {
                slide.CustomLayout = layout;
                return new OperationResult
                {
                    Success = true,
                    Action = "apply-layout",
                    Message = $"Applied layout '{layoutName}' to slide {slideIndex}",
                    FilePath = ctx.PresentationPath
                };
            }
            finally
            {
                ComUtilities.Release(ref layout!);
                ComUtilities.Release(ref slide!);
                ComUtilities.Release(ref slides!);
            }
        });
    }

    public OperationResult SetName(IPptBatch batch, int slideIndex, string name)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);

        return batch.Execute((ctx, ct) =>
        {
            dynamic slide = ((dynamic)ctx.Presentation).Slides.Item(slideIndex);
            try
            {
                slide.Name = name;
                return new OperationResult
                {
                    Success = true,
                    Action = "set-name",
                    Message = $"Set name of slide {slideIndex} to '{name}'",
                    FilePath = ctx.PresentationPath
                };
            }
            finally
            {
                ComUtilities.Release(ref slide!);
            }
        });
    }

    public OperationResult CloneWithReplace(IPptBatch batch, int slideIndex, int count, string searchText, string replaceText)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(searchText);
        ArgumentException.ThrowIfNullOrWhiteSpace(replaceText);

        return batch.Execute((ctx, ct) =>
        {
            dynamic pres = ctx.Presentation;
            dynamic slides = pres.Slides;
            dynamic sourceSlide = slides.Item(slideIndex);
            try
            {
                int created = 0;
                for (int c = 0; c < count; c++)
                {
                    dynamic duplicated = sourceSlide.Duplicate();
                    dynamic newSlide = duplicated.Item(1);
                    try
                    {
                        dynamic shapes = newSlide.Shapes;
                        try
                        {
                            int shapeCount = (int)shapes.Count;
                            for (int i = 1; i <= shapeCount; i++)
                            {
                                dynamic shape = shapes.Item(i);
                                try
                                {
                                    ReplaceTextInShape(shape, searchText, replaceText);
                                }
                                finally
                                {
                                    ComUtilities.Release(ref shape!);
                                }
                            }
                        }
                        finally
                        {
                            ComUtilities.Release(ref shapes!);
                        }

                        created++;
                    }
                    finally
                    {
                        ComUtilities.Release(ref newSlide!);
                        ComUtilities.Release(ref duplicated!);
                    }
                }

                return new OperationResult
                {
                    Success = true,
                    Action = "clone-with-replace",
                    Message = $"Created {created} clone(s) of slide {slideIndex}",
                    FilePath = ctx.PresentationPath
                };
            }
            finally
            {
                ComUtilities.Release(ref sourceSlide!);
                ComUtilities.Release(ref slides!);
            }
        });
    }

    public OperationResult Hide(IPptBatch batch, int slideIndex)
    {
        return batch.Execute((ctx, ct) =>
        {
            dynamic slide = ComUtilities.GetSlide(ctx.Presentation, slideIndex);
            dynamic? transition = null;
            try
            {
                // msoTrue = -1
                transition = ComUtilities.GetSlideShowTransition(slide);
                transition.Hidden = -1;
                return new OperationResult
                {
                    Success = true,
                    Action = "hide",
                    Message = $"Hidden slide {slideIndex} from slideshow",
                    FilePath = ctx.PresentationPath
                };
            }
            finally
            {
                ComUtilities.Release(ref transition!);
                ComUtilities.Release(ref slide!);
            }
        });
    }

    public OperationResult Unhide(IPptBatch batch, int slideIndex)
    {
        return batch.Execute((ctx, ct) =>
        {
            dynamic slide = ComUtilities.GetSlide(ctx.Presentation, slideIndex);
            dynamic? transition = null;
            try
            {
                // msoFalse = 0
                transition = ComUtilities.GetSlideShowTransition(slide);
                transition.Hidden = 0;
                return new OperationResult
                {
                    Success = true,
                    Action = "unhide",
                    Message = $"Unhidden slide {slideIndex} for slideshow",
                    FilePath = ctx.PresentationPath
                };
            }
            finally
            {
                ComUtilities.Release(ref transition!);
                ComUtilities.Release(ref slide!);
            }
        });
    }

    public OperationResult GetThumbnail(IPptBatch batch, int slideIndex, string destinationPath)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);

        return batch.Execute((ctx, ct) =>
        {
            // Ensure destination directory exists
            string? dir = Path.GetDirectoryName(destinationPath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                Directory.CreateDirectory(dir);

            dynamic slide = ((dynamic)ctx.Presentation).Slides.Item(slideIndex);
            try
            {
                slide.Export(destinationPath, "PNG", 320, 240);
                return new OperationResult
                {
                    Success = true,
                    Action = "get-thumbnail",
                    Message = $"Exported slide {slideIndex} thumbnail to '{destinationPath}'",
                    FilePath = ctx.PresentationPath
                };
            }
            finally
            {
                ComUtilities.Release(ref slide!);
            }
        });
    }

    public OperationResult Summary(IPptBatch batch)
    {
        return batch.Execute((ctx, ct) =>
        {
            dynamic pres = ctx.Presentation;
            dynamic slides = pres.Slides;
            dynamic pageSetup = pres.PageSetup;
            try
            {
                int slideCount = (int)slides.Count;
                float slideWidth = (float)pageSetup.SlideWidth;
                float slideHeight = (float)pageSetup.SlideHeight;

                bool hasNotesMaster = false;
                try { hasNotesMaster = Convert.ToInt32(pres.HasNotesMaster) != 0; } catch { }

                string templateName = "";
                try { templateName = pres.TemplateName?.ToString() ?? ""; } catch { }

                int totalShapes = 0;
                for (int i = 1; i <= slideCount; i++)
                {
                    dynamic slide = slides.Item(i);
                    try
                    {
                        totalShapes += ComUtilities.GetShapeCount(slide);
                    }
                    finally
                    {
                        ComUtilities.Release(ref slide!);
                    }
                }

                var message = $"Slides: {slideCount}, Dimensions: {slideWidth}x{slideHeight}pt, " +
                              $"HasNotesMaster: {hasNotesMaster}, TemplateName: '{templateName}', " +
                              $"TotalShapes: {totalShapes}";

                return new OperationResult
                {
                    Success = true,
                    Action = "summary",
                    Message = message,
                    FilePath = ctx.PresentationPath
                };
            }
            finally
            {
                ComUtilities.Release(ref pageSetup!);
                ComUtilities.Release(ref slides!);
            }
        });
    }

    public OperationResult SetDisplayMaster(IPptBatch batch, int slideIndex, bool display)
    {
        return batch.Execute((ctx, ct) =>
        {
            dynamic slide = ((dynamic)ctx.Presentation).Slides.Item(slideIndex);
            try
            {
                // msoTrue = -1, msoFalse = 0
                slide.DisplayMasterShapes = display ? -1 : 0;
                return new OperationResult
                {
                    Success = true,
                    Action = "set-display-master",
                    Message = display
                        ? $"Enabled master shapes on slide {slideIndex}"
                        : $"Disabled master shapes on slide {slideIndex}",
                    FilePath = ctx.PresentationPath
                };
            }
            finally
            {
                ComUtilities.Release(ref slide!);
            }
        });
    }

    /// <summary>
    /// Replaces text in a shape, recursing into grouped shapes (Type == 6).
    /// </summary>
    private static void ReplaceTextInShape(dynamic shape, string searchText, string replaceText)
    {
        // msoGroup = 6
        if (Convert.ToInt32(shape.Type) == 6)
        {
            dynamic groupItems = shape.GroupItems;
            try
            {
                int itemCount = (int)groupItems.Count;
                for (int g = 1; g <= itemCount; g++)
                {
                    dynamic groupChild = groupItems.Item(g);
                    try
                    {
                        ReplaceTextInShape(groupChild, searchText, replaceText);
                    }
                    finally
                    {
                        ComUtilities.Release(ref groupChild!);
                    }
                }
            }
            finally
            {
                ComUtilities.Release(ref groupItems!);
            }
            return;
        }

        if (Convert.ToInt32(shape.HasTextFrame) != 0)
        {
            dynamic textFrame = shape.TextFrame;
            dynamic textRange = textFrame.TextRange;
            try
            {
                string text = textRange.Text?.ToString() ?? "";
                if (text.Contains(searchText))
                {
                    textRange.Text = text.Replace(searchText, replaceText);
                }
            }
            finally
            {
                ComUtilities.Release(ref textRange!);
                ComUtilities.Release(ref textFrame!);
            }
        }
    }

    /// <summary>
    /// Canonical English names of the 11 layouts every Office theme ships, mapped to their
    /// fixed 1-based position in the master. PowerPoint localizes CustomLayout.Name and
    /// CustomLayout.MatchingName (on a German install "Blank" is reported as "Leer") and the
    /// COM API exposes no locale-independent identifier, so position is the only stable
    /// bridge from an English name to a localized layout.
    /// </summary>
    private static readonly Dictionary<string, int> CanonicalLayoutPositions =
        new(StringComparer.OrdinalIgnoreCase)
        {
            ["Title Slide"] = 1,
            ["Title and Content"] = 2,
            ["Section Header"] = 3,
            ["Two Content"] = 4,
            ["Comparison"] = 5,
            ["Title Only"] = 6,
            ["Blank"] = 7,
            ["Content with Caption"] = 8,
            ["Picture with Caption"] = 9,
            ["Title and Vertical Text"] = 10,
            ["Vertical Title and Text"] = 11,
        };

    private static dynamic? FindLayout(dynamic pres, string layoutName)
    {
        // PowerPoint COM: Presentation.Designs → Design.SlideMaster.CustomLayouts
        dynamic designs = pres.Designs;
        try
        {
            int designCount = (int)designs.Count;

            bool wantsPosition = CanonicalLayoutPositions.TryGetValue(layoutName, out int canonicalPosition);
            bool wantsIndex = int.TryParse(layoutName, out int requestedIndex) && requestedIndex >= 1;

            dynamic? nameMatch = null;
            dynamic? matchingNameMatch = null;
            dynamic? positionMatch = null;

            for (int d = 1; d <= designCount; d++)
            {
                dynamic design = designs.Item(d);
                dynamic master = design.SlideMaster;
                dynamic layouts = master.CustomLayouts;
                try
                {
                    int layoutCount = (int)layouts.Count;

                    for (int l = 1; l <= layoutCount; l++)
                    {
                        dynamic layout = layouts.Item(l);

                        string name = layout.Name?.ToString() ?? "";
                        if (nameMatch == null && string.Equals(name, layoutName, StringComparison.OrdinalIgnoreCase))
                        {
                            nameMatch = layout;
                            continue;
                        }

                        string matchingName = TryGetMatchingName(layout);
                        if (matchingNameMatch == null && matchingName.Length > 0
                            && string.Equals(matchingName, layoutName, StringComparison.OrdinalIgnoreCase))
                        {
                            matchingNameMatch = layout;
                            continue;
                        }

                        // Positional fallbacks only apply to the first design, where the
                        // standard Office layout order is meaningful.
                        bool positionalHit = d == 1
                            && positionMatch == null
                            && ((wantsPosition && l == canonicalPosition) || (wantsIndex && l == requestedIndex));

                        if (positionalHit)
                        {
                            positionMatch = layout;
                            continue;
                        }

                        ComUtilities.Release(ref layout!);
                    }
                }
                finally
                {
                    ComUtilities.Release(ref layouts!);
                    ComUtilities.Release(ref master!);
                    ComUtilities.Release(ref design!);
                }
            }

            // An exact name always wins over a localized positional guess.
            if (nameMatch != null)
            {
                ReleaseIfNotNull(ref matchingNameMatch);
                ReleaseIfNotNull(ref positionMatch);
                return nameMatch;
            }

            if (matchingNameMatch != null)
            {
                ReleaseIfNotNull(ref positionMatch);
                return matchingNameMatch;
            }

            return positionMatch;
        }
        finally
        {
            ComUtilities.Release(ref designs!);
        }
    }

    /// <summary>
    /// CustomLayout.MatchingName is not present on every layout object PowerPoint hands back,
    /// so probe it defensively. Only late-binding and COM failures are tolerated here.
    /// </summary>
    private static string TryGetMatchingName(dynamic layout)
    {
        try
        {
            return layout.MatchingName?.ToString() ?? "";
        }
        catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
        {
            return "";
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            return "";
        }
    }

    private static void ReleaseIfNotNull(ref dynamic? comObject)
    {
        if (comObject != null)
        {
            ComUtilities.Release(ref comObject!);
            comObject = null;
        }
    }

    /// <summary>
    /// Builds an error message that lists the layouts PowerPoint actually reports, so a
    /// caller on a localized install can see the real names instead of guessing.
    /// </summary>
    private static string BuildLayoutNotFoundMessage(dynamic pres, string layoutName)
    {
        var available = new List<string>();

        dynamic designs = pres.Designs;
        try
        {
            int designCount = (int)designs.Count;
            for (int d = 1; d <= designCount; d++)
            {
                dynamic design = designs.Item(d);
                dynamic master = design.SlideMaster;
                dynamic layouts = master.CustomLayouts;
                try
                {
                    int layoutCount = (int)layouts.Count;
                    for (int l = 1; l <= layoutCount; l++)
                    {
                        dynamic layout = layouts.Item(l);
                        try
                        {
                            string name = ComUtilities.SafeGetString(layout, "Name");
                            if (name.Length == 0)
                                name = $"Layout {l}";
                            available.Add($"{l}. {name.Replace("\r", "").Replace("\n", " ")}");
                        }
                        finally
                        {
                            ComUtilities.Release(ref layout!);
                        }
                    }
                }
                finally
                {
                    ComUtilities.Release(ref layouts!);
                    ComUtilities.Release(ref master!);
                    ComUtilities.Release(ref design!);
                }
            }
        }
        finally
        {
            ComUtilities.Release(ref designs!);
        }

        return $"Layout '{layoutName}' not found in this presentation. " +
            $"Available layouts: {string.Join(", ", available)}. " +
            "Layout names are localized by PowerPoint; canonical English names " +
            "(for example 'Blank' or 'Title Slide') and 1-based indexes are also accepted.";
    }

    public OperationResult CopyToClipboard(IPptBatch batch, int slideIndex)
    {
        return batch.Execute((ctx, ct) =>
        {
            dynamic slide = ((dynamic)ctx.Presentation).Slides.Item(slideIndex);
            try
            {
                slide.Copy();
                return new OperationResult
                {
                    Success = true,
                    Action = "copy",
                    Message = $"Copied slide {slideIndex} to clipboard",
                    FilePath = ctx.PresentationPath
                };
            }
            finally
            {
                ComUtilities.Release(ref slide!);
            }
        });
    }
}
