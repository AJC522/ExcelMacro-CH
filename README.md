# Excel schedule roll-forward macro

This Excel macro rolls a fixed three-week schedule forward by one week. It is
configured for this worksheet layout:

| Schedule item | Cells or columns |
| --- | --- |
| Activity Description | Column A |
| Sub or Self Perform | Column B |
| Day-of-week letters | Row 8 |
| Week 1 dates / activity entries | `C9:I9` / `C10:I29` |
| Week 2 dates / activity entries | `J9:P9` / `J10:P29` |
| Week 3 dates / activity entries | `Q9:W9` / `Q10:W29` |
| Materials | Column X |
| QC/Safety | Column Y |
| Comments | Column Z |

When run, the macro:

- records each `X` in Week 1 as a dated completion note in the activity's
  Comments cell;
- copies Week 2 into Week 1 and Week 3 into Week 2;
- clears manually entered values from Week 3 while retaining its formulas and
  formatting;
- advances the dates in row 9 by one week; and
- leaves columns A, B, X, Y, and Z unchanged, apart from adding completion
  notes to column Z.

Completion matching is case-insensitive, so either `X` or `x` is accepted. A
completion note is not added again if that date is already recorded for the
activity.

> **Important:** Make a backup copy of your workbook before you begin. Excel's
> **Undo** command cannot reverse the macro.

## Before you start

You will need:

- the desktop version of Excel (the macro does not run in Excel for the web);
- a workbook saved as an **Excel Macro-Enabled Workbook (`.xlsm`)**;
- a worksheet named `Schedule`; and
- the file [`vba/RollForwardThreeWeekSchedule.bas`](vba/RollForwardThreeWeekSchedule.bas)
  downloaded to your computer.

## Import the macro

1. Open the workbook in desktop Excel.
2. Open the Visual Basic Editor:
   - **Windows:** press **Alt+F11**.
   - **Mac:** choose **Tools > Macro > Visual Basic Editor**. Depending on your
     keyboard settings, **Option+F11** may also work.
3. In the Visual Basic Editor, choose **File > Import File**.
4. Select `RollForwardThreeWeekSchedule.bas`, then choose **Open**.
5. Choose **Debug > Compile VBAProject**. If no message appears, the check was
   successful.
6. Close the Visual Basic Editor and save the workbook as an `.xlsm` file.

## Run the macro

1. Verify that cell `C9` contains a real Excel date and that all dates across
   `C9:W9` are correct.
2. Place an `X` in the appropriate day cell for each completed activity.
3. Open Excel's **Macro** window:
   - **Windows:** press **Alt+F8**.
   - **Mac:** choose **Tools > Macro > Macros**.
4. Select `RollForwardThreeWeekSchedule`, then choose **Run**.
5. Read the confirmation message carefully. Choose **Yes** to update the
   schedule or **No** to leave it unchanged.
6. Wait for the “Schedule Updated” message, then save the workbook.

### Optional: add a button

For easier day-to-day use, add a button to the `Schedule` sheet and assign the
`RollForwardThreeWeekSchedule` macro to it.

## If something goes wrong

- **Compile error: “Expected: end of statement”:** Import the `.bas` file rather
  than pasting it. If you must paste it, omit the first `Attribute VB_Name` line.
- **Excel blocks the macro:** Reopen the workbook and choose **Enable Content**
  only if you trust the file. Your organization may require help from IT.
- **The start-date error appears:** Make sure `C9` contains a real Excel date.
- **A Comments-cell error appears:** Comments in `Z10:Z29` must be editable
  values, not formulas or Excel errors.

If an error occurs after the update begins, close the workbook **without
saving** and restore your backup. Some changes may already have been made, and
Excel cannot automatically roll them back.
