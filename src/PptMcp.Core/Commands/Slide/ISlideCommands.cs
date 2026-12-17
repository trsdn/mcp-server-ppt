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
    + "'choose' selects a slide and action from a goal; plan mode is read-only unless execute is requested. Only allow cloud with permission to send the goal and slide headings. "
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
    /// <param name="goal">Describe the target slide and intended operation.</param>
    /// <param name="allowCloud">Permit sending the goal, plan steps and short slide headings to a non-local endpoint.</param>
    /// <param name="threshold">Minimum probability for both selections, from 0.5 to 1.</param>
    /// <param name="steps">Optional JSON array of 1-10 strings or objects with text and action args. Step text alone is sent to the model. Execute only selected steps and address slides by slideId because indexes shift.</param>
    /// <param name="execute">Execute the plan in order in this session. Requires plan mode; runs only when every step is selected and its args validate, and stops at the first failed step.</param>
    [ServiceAction("choose")]
    SlideChoiceResult Choose(IPptBatch batch, string goal, bool allowCloud = false, double threshold = 0.75, string? steps = null, bool execute = false);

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
