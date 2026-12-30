# Document Toolkit

Version 10.1.1 for Open WebUI.

This patch preserves supported Excel printer settings and warns about ambiguous dates. When appending rows, check the updated totals, filters and conditional formatting before using the workbook.

[Check appended rows](../Install-V10.1.1.md#check-an-append) for missed totals, filter boundaries and conditional formatting. Review formula replacements and unusual input values before relying on a revised workbook.

[Format cells or remove obsolete tabs](../Install-V10.1.1.md#formatting-and-obsolete-tabs) on a copy. Inspect styles, gridlines and stored widths after editing.

Use `review_workpaper` with `report_name` to download a separate workbook with exceptions, tie-outs, formula results and direct references. See the [V10.1.1 review guide](../Install-V10.1.1.md#first-review-in-v1011).

Replace supported single-column array formulas and calculate selected tie-outs from source cells. See [Excel arrays and tie-outs](../Install-V10.1.1.md#excel-arrays-and-tie-outs) for examples and limits.

V9.2.3 and later reserve the Reviewed decision for manual spreadsheet entry. Confirm the final account in R. Start flagged notes with an English letter or digit. Rebuild pre-9.2.3 coding reviews from the originals. See the [upgrade instructions](../Install-V10.1.1.md#first-review-in-v1011).

Use `create_coding_review` to compare a transaction export with an optional register and prior coding. The new XLSX separates suggested accounts from final decisions. Review unmatched records, follow internal source links and resume a saved copy with `review_transactions` using `view="progress"`. No entries are posted.

V10.1.1 includes V9.1 review checks. Use an optional active account list, explicit balanced payment allocations and configurable date tolerance. Edit Coding columns O through Q and run `review_transactions` with `view="validate"` before handoff. Start from original inputs when migrating older reviews.

Select linked file positions with `preview_ids` for embedded previews. Use the latest compatible checkpoint as `resume_id` to switch groups while keeping decisions. Check Requests for missing or ambiguous evidence. The guide covers size limits, optional PDF rendering and what the checks can verify.

Inspect ranges on up to 20 visible XLSX tabs with `read_table` and `ranges_json`. Apply a set of value and formula changes in one copy with `edit_excel` and `sheet_edits_json`. The toolkit checks stored styles and worksheet layout before returning the file. See the installation guide for limits.

Use `review_transactions` for totals, vendor groups, possible duplicates and selected columns from a transaction export. Use `list_files` once and request the summary before paging through details. It can flag filename candidates for review. It does not verify document contents or post entries.

V10.1.1 supports multiple uploads in one private saved chat and reopening eligible PDF, XLSX and ZIP outputs by filename or reuse ID. Use a separate chat for each project. The toolkit checks the full upload inventory on the active branch.

Upload a ZIP to list and use supported documents inside it. Create a revised archive by selecting members and optionally specifying new folder paths. The installation guide includes limits and a test prompt.

## Installation

[Detailed installation guide](../Install-V10.1.1.md) · [JSON import file](../DocumentToolkit-V10.1.1.json)

For an existing V10.1 installation, [the V10.1 update guide](../Install-V10.1.md) explains how to retain the original tool ID. Both imports contain the same V10.1.1 Python source. Enable only one copy.

For manual installation, follow these steps.

1. Open DocumentToolkit.txt and copy its entire contents.
2. In Workspace → Tools, create a private tool and replace the starter code with the copied text.
3. Save the tool and enable it from the + menu in a new private saved chat.
4. Ask the model to call `check_capabilities` before attaching files.

Use native function calling when available. The diagnostic reports detected features and extension policy. Verify downloads separately using synthetic files.

## Files

DocumentToolkit.py and DocumentToolkit.txt are identical. Keep both copies in sync. Only one copy is needed in Open WebUI.

The tool uses the host's Python environment. Existing installations of Pillow, pypdf and PyMuPDF enable optional features. No provider credentials belong in these files.
