# T-Shirt Calculator

An Excel/VBA tool for estimating software-development level of effort (LOE), maintaining task-level estimates, and preparing a concise report for management review and client discussions.

Originally developed by **Jimmy Galindo (Me :D)** in 2022 and enhanced over time to support revisions to existing estimates as well as new projects.

> **Current release:** v2.3. Publish this README alongside the final tested `.xlsm` workbook.

## Features

- Create a new LOE by selecting a strategic business unit (SBU), naming the project, and entering tasks with minimum and maximum development hours.
- Calculate QA and UAT effort from configurable percentages, rounding each task-level component up to whole hours.
- Assign a Project ID to each new LOE and a unique Task ID to each task.
- Retrieve an existing project into **Main** to revise descriptions or hours, add tasks, or remove tasks without creating another Project ID.
- Save revisions to **Detailed_Tasks** and refresh the corresponding record in **Summary_Hours**.
- Display a management-facing task breakdown and finalized summary in **Find**.
- Track original creation date and last modification date/time.
- Warn when a historical project's displayed detail and stored summary do not agree.

## Requirements

- Desktop **Microsoft Excel for Windows** with VBA/macros enabled and support for macro-enabled workbooks (`.xlsm`).
- Permission to run macros under your organization's security policies.
- No external database or service is required for core storage: project and task records are kept in workbook worksheets.

> **Security:** Only enable macros in a workbook obtained from a trusted source. Review the VBA code before running it. Do not disable organizational macro protections globally.

## Getting started

1. Download the latest `.xlsm` workbook from this repository.
2. Open it in desktop Excel and enable macros only if you trust the file and your organization's policies allow it.
3. Review **Configuration** to understand QA/UAT percentages and T-shirt size thresholds. Changes affect future calculations.
4. Go to **Main**, select an SBU, enter a project name, and add one or more tasks with minimum and maximum development hours.
5. Review the calculated LOE and click **Save** when the estimation session is complete.
6. Use **Find** to retrieve the saved project and prepare the task breakdown and summary for management.

## Worksheets

| Sheet | Purpose |
| --- | --- |
| **Main** | Estimation workspace for new and existing projects; contains task inputs, hidden calculation columns, and Save/Find/Clear controls. |
| **Configuration** | QA and UAT percentages and T-shirt sizing thresholds. |
| **Summary_Hours** | One summary record per Project ID, including calculated components, totals, T-shirt size, creation date, and Last Modified. |
| **Detailed_Tasks** | Task-level records linked by Project ID, including unique Task IDs, development hours, and `Estimated Total Hrs`. |
| **Find** | Management-facing retrieval and reporting view with task breakdown and saved summary. |

## Workflows

### Create a new estimate

1. Leave the existing-project selector empty.
2. Select an SBU and enter the project name in **Main**.
3. Enter each task description and its **Min Hrs.** and **Max Hrs.** values.
4. Click **Save**. The workbook validates the entries, creates a Project ID, stores the summary and valid tasks, and clears Main for the next estimation.

Completely blank task rows are ignored. An estimate must contain at least one valid task.

### Revise an existing estimate

1. In **Main**, select an existing Project ID and click **Find** to load it.
2. Change a task's description or estimated hours, add new rows for new tasks, or delete entire task rows to remove tasks.
3. Click **Save**. The workbook distinguishes existing tasks by Task ID, inserts new tasks under the same Project ID, and removes missing tasks after confirmation.
4. On success, it updates **Detailed_Tasks**, **Summary_Hours**, and **Last Modified**, then clears Main.

Selecting a Project ID without loading it is not sufficient to edit it. If deletion is proposed, choosing **No** cancels the save and leaves Main populated. Invalid input likewise leaves the form available for correction.

### Prepare a management report

1. Open **Find** and retrieve the Project ID.
2. Review the task breakdown and summary.
3. Share the relevant report area through your normal approved process.

The summary in Find comes from **Summary_Hours**. For tasks with a stored `Estimated Total Hrs`, Find displays that saved figure. Older tasks without it use a display-only calculation based on current configuration; if the detailed total differs from the saved summary, the workbook warns the user to review/revise the estimate in Main before re-sharing it.

## Calculation rules

For each task, QA and UAT hours are derived from the configured percentages. Each component is rounded **up** to a whole hour:

```text
Task Min QA  = ROUNDUP(Task Min Dev Hours * QA percentage, 0)
Task Min UAT = ROUNDUP(Task Min Dev Hours * UAT percentage, 0)
Task Max QA  = ROUNDUP(Task Max Dev Hours * QA percentage, 0)
Task Max UAT = ROUNDUP(Task Max Dev Hours * UAT percentage, 0)

Estimated Total Hrs (task) = Task Max Dev Hours + Task Max QA + Task Max UAT
Project Total Max Hrs      = SUM(Estimated Total Hrs for all tasks)
```

Minimum totals follow the same per-task rounding principle. The resulting project total is evaluated against T-shirt size thresholds in **Configuration**.

Task input rules:

- Min and Max hours must be numeric and **at least 1**; decimal development-hour inputs are allowed.
- Max hours must be greater than or equal to Min hours.
- Descriptions are required for populated tasks and are stored in uppercase.
- Blank rows are ignored; a project cannot be saved with zero valid tasks.

## Data model and dates

- **Project ID:** Identifies an LOE across summary and detail records; preserved when revising the LOE.
- **Task ID:** Identifies an individual task; existing IDs are preserved, while newly added tasks receive new IDs.
- **Creation Date:** Set when a new LOE is created and preserved on subsequent edits.
- **Last Modified:** Left blank for a newly created LOE; updated with date and time when an existing LOE is successfully saved. A successful save may update this timestamp even if no task values changed.
- **Estimated Total Hrs:** Saved for newly created tasks and refreshed for all remaining tasks when an existing LOE is saved under the updated calculation model.

The Task ID column in Main is hidden to discourage accidental changes; hiding is not a security control.

## Important notes and limitations

- **Historical estimates:** Older saved summaries are retained. A legacy task without `Estimated Total Hrs` may display a current-rule fallback that does not reconcile with the historical summary. The warning does not change stored records.
- **Editing older estimates:** Saving a revision recalculates that project's remaining task totals using current configuration and updates its saved summary. Review numbers before sharing a revised LOE.
- **Filters:** When a confirmed task deletion requires it, the save workflow clears active filters on the detailed task table to avoid Excel's filtered-table deletion error. This changes the user's table view.
- **No transaction rollback:** The VBA workflow validates before saving, but unexpected runtime errors can still leave partially written records. Keep backups and test changes on a copy.
- **Not a multi-user database:** Avoid simultaneous editing of separate copies and then merging them; Project IDs and task records are stored within the workbook.
- **No audit history:** Last Modified records the latest successful save, not a complete record of previous versions or approvals.

## Troubleshooting

| Symptom | Check |
| --- | --- |
| Buttons do nothing | Confirm the workbook is open in desktop Excel and macros are permitted. |
| Save refuses to update | Select the existing Project ID and click Find in Main before saving. |
| Save reports invalid hours | Use numeric Min/Max values >= 1 and ensure Max >= Min. |
| Historical report totals differ | Review the historical-estimate warning and stored `Summary_Hours` values. If a revised report is needed, load and review the LOE in Main. |
| Unexpected task deletion prompt | Review the rows removed from Main; choose **No** to cancel and reload if necessary. |
| Excel reports a filtered-table deletion error | Check active filters in `Detailed_Tasks`; the latest workflow should clear them before confirmed deletions. |
| Calculations change after clearing Main | Confirm the calculated-column formulas (including `ROUNDUP`) are restored in the initial table row. |

## VBA modules

- **`tshirtDataHandler`**: Loading and saving projects, new-project validation, task synchronization, summary updates, clearing Main, and task-estimate synchronization.
- **`FindsTShirts`**: Retrieving the management report, task details, and stored summary; historical fallback and discrepancy warnings.
- **Worksheet event handlers**: Buttons in Main and Find invoke the relevant procedures.

For development, open the VBA editor with **Alt+F11** and use **Debug > Compile VBAProject** after changes. Always test with a backup copy.

## Suggested release verification

Before publishing a changed workbook, verify:

1. Create an LOE with multiple valid tasks and blank rows; save and check both storage tables.
2. Retrieve it in Find; check task totals against the summary.
3. Load it in Main; update one task, insert one, and delete one; save and verify IDs and totals.
4. Verify deletion cancellation, invalid-input handling, and automatic clearing after success.
5. Verify Creation Date stays unchanged and Last Modified updates.
6. Test a historical LOE with missing task totals and confirm its warning behavior.
7. Verify a filtered `Detailed_Tasks` table does not block a confirmed deletion.

## Version history

| Version | Notes |
| --- | --- |
| **v2.3** | Expanded editing workflow; task insert/update/delete; per-task rounded estimates; summary synchronization; historical warnings; Last Modified; validation and filter handling. |
| Earlier versions | Original new-estimate calculator and Find/reporting workflows, developed and enhanced since 2022. |

## Contributing

Issues and pull requests are welcome where repository collaboration is enabled. For changes to calculation rules or data structure, include a before/after example and regression-test results. Avoid committing real client/project estimates or other confidential business information to a public repository.
