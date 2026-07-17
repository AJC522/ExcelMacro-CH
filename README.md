# Excel schedule roll-forward macro

This Excel macro moves a three-week schedule forward by one week. It also:

- adds a completion note to finished tasks;
- moves Week 2 into Week 1 and Week 3 into Week 2;
- creates a blank Week 3; and
- updates the dates shown on the schedule.

> **Important:** Make a backup copy of your workbook before you begin. Excel's
> **Undo** command cannot reverse the macro.

## Before you start

You will need:

- the desktop version of Excel (the macro does not run in Excel for the web);
- a workbook saved as an **Excel Macro-Enabled Workbook (`.xlsm`)**; and
- the file [`vba/RollForwardThreeWeekSchedule.bas`](vba/RollForwardThreeWeekSchedule.bas)
  downloaded to your computer.

The initial setup is done only once for each workbook. If someone has already
set up the macro in your workbook, skip to [Run the macro](#run-the-macro).

## One-time setup

### 1. Check the worksheet and task table

Open the workbook and confirm the following items. Spelling, capitalization,
and spaces must match exactly.

- The schedule worksheet is named `Schedule`.
- The task table is named `TasksTable`.
- The table has columns named `Task`, `Remaining Items`, and `Comments`.

To check a table's name, click anywhere inside the table, open the **Table
Design** tab, and look at the **Table Name** box.

### 2. Import the macro

1. Open the workbook in desktop Excel.
2. Open the Visual Basic Editor:
   - **Windows:** press **Alt+F11**.
   - **Mac:** choose **Tools > Macro > Visual Basic Editor**. Depending on your
     keyboard settings, **Option+F11** may also work.
3. In the Visual Basic Editor, choose **File > Import File**.
4. Select `RollForwardThreeWeekSchedule.bas`, then choose **Open**.
5. Choose **Debug > Compile VBAProject**. If no message appears, the check was
   successful.
6. Close the Visual Basic Editor and save the workbook. Confirm that the file
   type is **Excel Macro-Enabled Workbook (`.xlsm`)**.

### 3. Name the schedule areas

The macro uses named areas so it knows which cells to move and which cells hold
dates. Create each name in the table below.

An easy way to name cells is:

1. On the `Schedule` sheet, select the cell or block of cells.
2. Click the **Name Box** to the left of the formula bar (it normally shows a
   cell address such as `A1`).
3. Type the name exactly as shown below, then press **Enter**.

| Name | Cells to select |
| --- | --- |
| `Week1_Content` | The information that should be copied for Week 1 |
| `Week2_Content` | The same-sized area for Week 2 |
| `Week3_Content` | The same-sized area for Week 3 |
| `BlankWeek_Content` | A blank template with the same rows and columns as each week |
| `Week1_Dates` | The seven date cells for Week 1 |
| `Week2_Dates` | The seven date cells for Week 2 |
| `Week3_Dates` | The seven date cells for Week 3 |
| `Schedule_Start_Date` | The single cell containing the first date of Week 1 |

Follow these rules when selecting the cells:

- All named cells must be on the `Schedule` sheet.
- The four `Content` areas must be solid rectangular blocks with exactly the
  same number of rows and columns.
- Each `Dates` area must contain exactly seven cells in the order the dates
  should be filled.
- Do **not** include date cells or the `Comments` column in any `Content` area.
- `Schedule_Start_Date` must be one cell containing a real Excel date.
- Cells in the `Comments` column must be ordinary editable cells, not formulas
  or errors.

#### Optional week headings

If the schedule displays headings such as “Week of 07/20/26 - 07/26/26,” name
those heading cells `Week1_Header`, `Week2_Header`, and `Week3_Header`. The macro
will update them automatically. These names are optional.

## Run the macro

1. Save and close any other work you do not want to risk losing.
2. In the `Remaining Items` column, enter `0` for each completed task.
3. Open Excel's **Macro** window:
   - **Windows:** press **Alt+F8**.
   - **Mac:** choose **Tools > Macro > Macros**.
4. Select `RollForwardThreeWeekSchedule`, then choose **Run**.
5. Read the confirmation message carefully. Choose **Yes** to update the
   schedule or **No** to leave it unchanged.
6. Wait for the “Schedule Updated” message, then save the workbook.

For each completed task, the macro adds a dated “completed” note to the
`Comments` column without deleting existing comments. It will not add the same
completion note twice.

### Optional: add a button

For easier day-to-day use, add a button to the `Schedule` sheet and assign the
`RollForwardThreeWeekSchedule` macro to it. The exact button steps differ by
Excel version; look for **Button** under the **Developer** tab, then choose the
macro when Excel asks which one to assign.

## If something goes wrong

- **Compile error: “Expected: end of statement”:** This usually means the
  contents of the `.bas` file were pasted into the code window instead of
  imported. The first line, `Attribute VB_Name = "RollForwardThreeWeekSchedule"`,
  is module metadata that Excel understands during **File > Import File**, but
  it is not valid when pasted into the Visual Basic Editor. Remove the pasted
  module, then import the `.bas` file by following [Step 2](#2-import-the-macro).
  If importing is not possible and you must paste the code, start with
  `Option Explicit` on line 2 and do not paste the `Attribute VB_Name` line.
- **Excel blocks the macro:** Reopen the workbook and choose **Enable Content**
  or **Enable Macros** only if you trust this file. Your organization may
  require help from its IT team.
- **A name cannot be found:** Check the names under **Formulas > Name Manager**.
  Correct any spelling differences and make sure each name points to the
  `Schedule` sheet.
- **A content-area error appears:** Make sure all four `Content` areas are
  single rectangles of identical size and do not include the `Comments` column.
- **A date-area error appears:** Make sure each `Dates` area contains exactly
  seven cells and `Schedule_Start_Date` contains a valid date.
- **A table or column error appears:** Check that the table and column names
  exactly match the names in [Step 1](#1-check-the-worksheet-and-task-table).

If an error occurs after the update has started, close the workbook **without
saving** and restore your backup. Some changes may already have been made, and
Excel cannot automatically roll them back.
