using PptMcp.ComInterop.Session;
using PptMcp.Core.Attributes;
using PptMcp.Core.Models;

namespace PptMcp.Core.Commands.Slide;

/// <summary>
/// Slide lifecycle commands: list, read, create, duplicate, move, delete.
/// </summary>
[ServiceCategory("slide")]
[McpTool("slide", Title = "Slide Operations", Destructive = true, Category = "slides",
    Description = "Create, duplicate, move, delete, and inspect slides. The foundation tool — use before shape/text/chart. "
    + "WORKFLOW: file(open) → slide(create, layoutName='Blank') → shape(add-shape) → text(set). "
    + "layout_name: 'Title Slide', 'Title and Content', 'Blank', 'Two Content', 'Section Header', 'Title Only' (from master). "
    + "Use 'list' to see all slides. 'read' for detailed slide info with all shapes. "
    + "'choose' selects a slide and action from a goal; plan mode is read-only unless execute is requested. "
    + "'run' takes either steps against the current deck or allowed (approved shape edits in model-chosen order, no deck discovery). "
    + "'verify' checks an expectation against the slide headings. Only allow cloud with permission to send the goal and step text/headings or public labels/action names. "
    + "model/account/escalate override decision settings per call. "
    + "'summary' for presentation overview. 'clone-with-replace' for mail-merge style duplication. "
    + "All indices are 1-based. position=0 means 'at end'.")]
public interface ISlideCommands
{
    /// <summary>
    /// List all slides in the presentation with metadata.
    /// </summary>
    [ServiceAction("list")]
    SlideListResult List(IPptBatch batch);

    /// <summary>Choose an existing slide and operation in one model request; optional plan execution runs selected steps in this session.</summary>
    /// <param name="batch">Current PowerPoint session.</param>
    /// <param name="goal">Describe the target slide and intended operation (choose), or the overall goal (run). Keep private details out of the goal.</param>
    /// <param name="allowCloud">Permit sending the goal or expectation and step text/slide headings or public labels/action names to a non-local endpoint.</param>
    /// <param name="threshold">Minimum probability for each selection (verify: for verified; not-verified needs at most 1 - threshold), from 0.5 to 1.</param>
    /// <param name="steps">JSON array of strings or objects with text and action args (choose: optional, 1-10; run: 1-20 instead of allowed). Only step text, not args, goes to the model.</param>
    /// <param name="execute">Execute the plan in order in this session. Requires plan mode; runs only when every step is selected and its args validate, and stops at the first failed step.</param>
    /// <param name="model">Per-request decision model ID or preset (ms11, luna); overrides the configured model.</param>
    /// <param name="account">Per-request GitHub CLI account for gh authentication.</param>
    /// <param name="escalate">Per-request escalation: auto, luna, ms11, none or a model ID.</param>
    [ServiceAction("choose")]
    SlideChoiceResult Choose(IPptBatch batch, string goal, bool allowCloud = false, double threshold = 0.75, string? steps = null, bool execute = false,
        string? model = null, string? account = null, string? escalate = null);

    /// <summary>Resolve steps against current slide headings or let the model order approved shape edits in this session.</summary>
    /// <param name="batch">Current PowerPoint session.</param>
    /// <param name="goal">Overall public goal.</param>
    /// <param name="steps">JSON array of 1-20 strings or objects with text and action args. Use either steps or allowed.</param>
    /// <param name="allowCloud">Permit sending the goal and step text/slide headings or public labels/action names to a non-local endpoint.</param>
    /// <param name="threshold">Minimum probability for each selection, from 0.5 to 1.</param>
    /// <param name="model">Per-request decision model ID or preset (ms11, luna).</param>
    /// <param name="account">Per-request GitHub CLI account for gh authentication.</param>
    /// <param name="escalate">Per-request escalation: auto, luna, ms11, none or a model ID.</param>
    /// <param name="allowed">Run only, instead of steps: JSON array of 1-20 {label,action,args} edits. Use unique public labels. Local args: slideIndex (1-based), shapeName and text (text.set), altText (shape.set-alt-text) or colorHex (shape.set-fill: #RRGGBB or none).</param>
    [ServiceAction("run")]
    SlideRunResult Run(IPptBatch batch, string goal, string? steps = null, bool allowCloud = false, double threshold = 0.75,
        string? model = null, string? account = null, string? escalate = null, string? allowed = null);

    /// <summary>Check whether an expectation holds for the deck's current slide headings: verified, not-verified or uncertain.</summary>
    /// <param name="batch">Current PowerPoint session.</param>
    /// <param name="expectation">Expectation to check against the slide headings, at most 500 characters.</param>
    /// <param name="allowCloud">Permit sending the expectation and short slide headings to a non-local endpoint.</param>
    /// <param name="threshold">Minimum probability for verified (or maximum 1-threshold for not-verified), from 0.5 to 1.</param>
    /// <param name="model">Per-request decision model ID or preset (ms11, luna).</param>
    /// <param name="account">Per-request GitHub CLI account for gh authentication.</param>
    /// <param name="escalate">Per-request escalation: auto, luna, ms11, none or a model ID.</param>
    [ServiceAction("verify")]
    SlideVerifyResult Verify(IPptBatch batch, string expectation, bool allowCloud = false, double threshold = 0.75,
        string? model = null, string? account = null, string? escalate = null);

    /// <summary>
    /// Get detailed information about a specific slide including all shapes.
    /// </summary>
    /// <param name="batch">Batch context</param>
    /// <param name="slideIndex">1-based slide index</param>
    [ServiceAction("read")]
    SlideDetailResult Read(IPptBatch batch, int slideIndex);

    /// <summary>
    /// Add a new slide at the specified position with a layout.
    /// </summary>
    /// <param name="batch">Batch context</param>
    /// <param name="position">1-based insert position (0 = at end)</param>
    /// <param name="layoutName">Layout name from the slide master (e.g. "Title Slide", "Blank")</param>
    [ServiceAction("create")]
    OperationResult Create(IPptBatch batch, int position, string layoutName);

    /// <summary>
    /// Duplicate an existing slide.
    /// </summary>
    /// <param name="batch">Batch context</param>
    /// <param name="slideIndex">1-based index of slide to duplicate</param>
    [ServiceAction("duplicate")]
    OperationResult Duplicate(IPptBatch batch, int slideIndex);

    /// <summary>
    /// Move a slide to a new position.
    /// </summary>
    /// <param name="batch">Batch context</param>
    /// <param name="slideIndex">1-based index of slide to move</param>
    /// <param name="newPosition">1-based target position</param>
    [ServiceAction("move")]
    OperationResult Move(IPptBatch batch, int slideIndex, int newPosition);

    /// <summary>
    /// Delete a slide by index.
    /// </summary>
    /// <param name="batch">Batch context</param>
    /// <param name="slideIndex">1-based index of slide to delete</param>
    [ServiceAction("delete")]
    OperationResult Delete(IPptBatch batch, int slideIndex);

    /// <summary>
    /// Apply a layout to an existing slide.
    /// </summary>
    /// <param name="batch">Batch context</param>
    /// <param name="slideIndex">1-based slide index</param>
    /// <param name="layoutName">Layout name from the slide master</param>
    [ServiceAction("apply-layout")]
    OperationResult ApplyLayout(IPptBatch batch, int slideIndex, string layoutName);

    /// <summary>Set the name of a slide.</summary>
    /// <param name="batch">Batch context</param>
    /// <param name="slideIndex">1-based slide index</param>
    /// <param name="name">New name for the slide</param>
    [ServiceAction("set-name")]
    OperationResult SetName(IPptBatch batch, int slideIndex, string name);

    /// <summary>
    /// Clone a slide multiple times and replace text placeholders in each clone.
    /// </summary>
    /// <param name="batch">Batch context</param>
    /// <param name="slideIndex">1-based index of the source slide to clone</param>
    /// <param name="count">Number of clones to create</param>
    /// <param name="searchText">Text to search for in each clone</param>
    /// <param name="replaceText">Text to replace with in each clone</param>
    [ServiceAction("clone-with-replace")]
    OperationResult CloneWithReplace(IPptBatch batch, int slideIndex, int count, string searchText, string replaceText);

    /// <summary>
    /// Hide a slide so it is skipped during slideshow playback.
    /// </summary>
    /// <param name="batch">Batch context</param>
    /// <param name="slideIndex">1-based slide index</param>
    [ServiceAction("hide")]
    OperationResult Hide(IPptBatch batch, int slideIndex);

    /// <summary>
    /// Unhide a slide so it is included during slideshow playback.
    /// </summary>
    /// <param name="batch">Batch context</param>
    /// <param name="slideIndex">1-based slide index</param>
    [ServiceAction("unhide")]
    OperationResult Unhide(IPptBatch batch, int slideIndex);

    /// <summary>
    /// Export a slide as a PNG thumbnail to the specified file path.
    /// </summary>
    /// <param name="batch">Batch context</param>
    /// <param name="slideIndex">1-based slide index</param>
    /// <param name="destinationPath">Full path for the output PNG file</param>
    [ServiceAction("get-thumbnail")]
    OperationResult GetThumbnail(IPptBatch batch, int slideIndex, string destinationPath);

    /// <summary>
    /// Get a summary of the presentation including slide count, dimensions, and metadata.
    /// </summary>
    /// <param name="batch">Batch context</param>
    [ServiceAction("summary")]
    OperationResult Summary(IPptBatch batch);

    /// <summary>
    /// Show or hide master slide shapes (background graphics) on a slide.
    /// </summary>
    /// <param name="batch">Batch context</param>
    /// <param name="slideIndex">1-based slide index</param>
    /// <param name="display">Whether to display master shapes</param>
    [ServiceAction("set-display-master")]
    OperationResult SetDisplayMaster(IPptBatch batch, int slideIndex, bool display);

    /// <summary>
    /// Copy a slide to the clipboard.
    /// </summary>
    /// <param name="batch">Batch context</param>
    /// <param name="slideIndex">1-based slide index</param>
    [ServiceAction("copy")]
    OperationResult CopyToClipboard(IPptBatch batch, int slideIndex);
}
