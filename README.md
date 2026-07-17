# Excel schedule roll-forward macro

This repository stores an importable VBA module for rolling a three-week Excel
schedule forward and recording completed tasks.

## Deploy

1. Open the target macro-enabled workbook (`.xlsm`) in desktop Excel.
2. Press **Alt+F11**, choose **File > Import File**, and import
   `vba/RollForwardThreeWeekSchedule.bas`.
3. Confirm that the workbook contains a worksheet named `Schedule`, a table named
   `TasksTable`, and the columns `Task`, `Remaining Items`, and `Comments`.
4. Define the required workbook or worksheet names: `Week1_Content`,
   `Week2_Content`, `Week3_Content`, `BlankWeek_Content`, `Week1_Dates`,
   `Week2_Dates`, `Week3_Dates`, and `Schedule_Start_Date`.
5. Keep date cells and the `Comments` column outside all four content ranges. Each
   content range must be a same-sized contiguous range on `Schedule`; each dates
   range must contain seven contiguous cells on `Schedule`; and the start-date
   name must refer to one valid date cell on `Schedule`.
6. Optionally define `Week1_Header`, `Week2_Header`, and `Week3_Header` on
   `Schedule`. In the VBA editor, run **Debug > Compile VBAProject**, save the
   workbook, and assign `RollForwardThreeWeekSchedule` to a button if desired.

The macro asks for confirmation before modifying the workbook. It validates the
layout and Comments cells before writing, preserves Excel application settings,
uses late-binding-free VBA for Windows and macOS compatibility, and reports any
runtime error. As with all VBA changes, test on a backup first: Excel Undo cannot
reverse the operation, and a runtime failure during copying cannot roll back
already-applied workbook changes.
