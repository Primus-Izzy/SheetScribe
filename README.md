# SheetScribe

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy)

## 1. Summary

This Google Sheets add-on provides a simple yet powerful way to capture snapshots of a data range and visually compare different versions. While Google Sheets has its own revision history, it can be difficult to use for analytical purposes. This tool allows users to create named snapshots of their data and then generate a color-coded "diff" that highlights what has been added, removed, or changed between any two snapshots.

## 2. Core Features

*   **Take Snapshot:** Capture the current state of a selected range and save it as a named snapshot (e.g., "End of Q1", "After data cleaning").
*   **List Snapshots:** View a list of all snapshots taken for the current sheet.
*   **Visual Diff:** Compare two snapshots and generate a new sheet that visually highlights the differences:
    *   **Added rows:** Highlighted in green.
    *   **Removed rows:** Highlighted in red.
    *   **Changed cells:** Highlighted in yellow.
*   **Changed-Cells Diff:** "List Only Changed Cells" produces a compact report with one row per cell that actually differs — cell reference, row, column, before and after — colour-coded by whether the cell was added, removed or modified. Values and colours are each written in a single batched operation.
*   **Restore to a Point in Time:** Restore any snapshot back into the sheet and range it came from. Before anything is overwritten you must answer YES to a confirmation naming the target sheet, the range and the row and column counts, and a safety snapshot of the current contents is taken first so the restore itself can be undone.
*   **Retention Policy:** Keep at most N snapshots and/or delete anything older than N days, optionally including snapshots you took by hand. The policy can be previewed (it lists exactly what would go), applied on demand behind a YES/NO confirmation, and runs automatically after each scheduled snapshot.
*   **Export Diff:** Export the visual diff report as a PDF or a separate Google Sheet.

## 3. Technical Stack

*   **Backend:** Google Apps Script.
*   **Frontend:** A sidebar created with HTML Service will be used for taking snapshots, listing snapshots, and selecting which snapshots to compare.
*   **Data Storage:** Snapshots will be stored in hidden sheets within the same spreadsheet. Each hidden sheet will be named with a prefix (e.g., `snapshot_`) followed by the name of the snapshot.

## 4. Implementation Roadmap

### Phase 1: Manual Snapshots (MVP)
*   Create a sidebar that allows the user to select a range and enter a name for a snapshot.
*   When the user clicks "Take Snapshot", the script will copy the selected range to a new, hidden sheet.
*   Implement the basic diff functionality. The user can select two snapshots from a list, and the script will generate a new sheet with the comparison.
*   The diff algorithm will compare the two snapshot sheets row by row and cell by cell, highlighting differences.

### Phase 2: Time-Based Snapshots
*   Allow users to schedule automatic snapshots to be taken at regular intervals (e.g., daily, weekly).
*   Use time-based triggers in Apps Script to run the snapshot process in the background.

### Phase 3: Change Explanations
*   Enhance the diff report to provide more context about the changes. For example, for a changed cell, it could show the old value and the new value.
*   Add a summary section to the diff report that shows the total number of added, removed, and changed rows.

### Phase 4: Approval Gating Integration
*   Integrate with the "On-Edit Audit Log & Two-Person Approval" add-on. For example, a snapshot could be automatically taken whenever a change is approved.

## 5. Market and Competition

*   **Target Audience:** Financial analysts, data scientists, and anyone who needs to track changes in their data over time.
*   **Key Competitors:** There are not many direct competitors in the Google Sheets add-on market that offer this specific functionality. Some advanced users may use Git for version control of their data, but this is too complex for the average user.
*   **Competitive Advantage:**
    *   **Simplicity:** Provides a much simpler way to version control data than using tools like Git.
    *   **Visual Feedback:** The color-coded diff report is easy to understand.
    *   **Integration:** Works seamlessly within the Google Sheets environment.

## 6. Go-To-Market Strategy

*   **Positioning:** "Git for Google Sheets, but simpler."
*   **Distribution:** Publish on the Google Workspace Marketplace.
*   **Content:** Create tutorials on how to use the add-on for specific use cases, such as tracking changes in a financial model or collaborating on a dataset.

## 7. Technical Feasibility and Quotas

*   The application is technically feasible using Google Apps Script.
*   **Quotas to consider:**
    *   **Number of sheets:** A large number of snapshots will result in a large number of hidden sheets, which could potentially slow down the spreadsheet. Users should be advised to delete old, unneeded snapshots.
    *   **Script runtime:** The diff algorithm could be slow for very large datasets. The code should be optimized for performance.
    *   **Spreadsheet size:** Storing many snapshots could increase the overall size of the spreadsheet.