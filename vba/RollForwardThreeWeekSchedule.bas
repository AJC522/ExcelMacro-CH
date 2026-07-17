Attribute VB_Name = "RollForwardThreeWeekSchedule"
Option Explicit

' Workbook configuration.
Private Const SCHEDULE_SHEET_NAME As String = "Schedule"
Private Const TASK_TABLE_NAME As String = "TasksTable"
Private Const TASK_COLUMN_NAME As String = "Task"
Private Const REMAINING_COLUMN_NAME As String = "Remaining Items"
Private Const COMMENTS_COLUMN_NAME As String = "Comments"
Private Const WEEK1_CONTENT_NAME As String = "Week1_Content"
Private Const WEEK2_CONTENT_NAME As String = "Week2_Content"
Private Const WEEK3_CONTENT_NAME As String = "Week3_Content"
Private Const BLANK_WEEK_CONTENT_NAME As String = "BlankWeek_Content"
Private Const WEEK1_DATES_NAME As String = "Week1_Dates"
Private Const WEEK2_DATES_NAME As String = "Week2_Dates"
Private Const WEEK3_DATES_NAME As String = "Week3_Dates"
Private Const SCHEDULE_START_DATE_NAME As String = "Schedule_Start_Date"
Private Const WEEK1_HEADER_NAME As String = "Week1_Header"
Private Const WEEK2_HEADER_NAME As String = "Week2_Header"
Private Const WEEK3_HEADER_NAME As String = "Week3_Header"
Private Const DAYS_SHOWN_PER_WEEK As Long = 7
Private Const WEEK_SHIFT_DAYS As Long = 7

Public Sub RollForwardThreeWeekSchedule()
    Dim scheduleSheet As Worksheet
    Dim week1Content As Range, week2Content As Range
    Dim week3Content As Range, blankWeekContent As Range
    Dim week1Dates As Range, week2Dates As Range, week3Dates As Range
    Dim scheduleStartDate As Range
    Dim oldCalculation As XlCalculation
    Dim oldScreenUpdating As Boolean, oldEnableEvents As Boolean
    Dim oldDisplayAlerts As Boolean, statesCaptured As Boolean
    Dim oldStatusBar As Variant
    Dim currentStartDate As Date, newStartDate As Date
    Dim completedTaskCount As Long, response As VbMsgBoxResult
    Dim confirmationText As String

    On Error GoTo UpdateFailed

    Set scheduleSheet = ThisWorkbook.Worksheets(SCHEDULE_SHEET_NAME)
    Set week1Content = RequireNamedRange(WEEK1_CONTENT_NAME)
    Set week2Content = RequireNamedRange(WEEK2_CONTENT_NAME)
    Set week3Content = RequireNamedRange(WEEK3_CONTENT_NAME)
    Set blankWeekContent = RequireNamedRange(BLANK_WEEK_CONTENT_NAME)
    Set week1Dates = RequireNamedRange(WEEK1_DATES_NAME)
    Set week2Dates = RequireNamedRange(WEEK2_DATES_NAME)
    Set week3Dates = RequireNamedRange(WEEK3_DATES_NAME)
    Set scheduleStartDate = RequireNamedRange(SCHEDULE_START_DATE_NAME)

    ValidateWeeklyContentRanges scheduleSheet, week1Content, week2Content, _
        week3Content, blankWeekContent
    ValidateDateRange scheduleSheet, week1Dates, WEEK1_DATES_NAME
    ValidateDateRange scheduleSheet, week2Dates, WEEK2_DATES_NAME
    ValidateDateRange scheduleSheet, week3Dates, WEEK3_DATES_NAME
    ValidateSingleCell scheduleSheet, scheduleStartDate, _
        SCHEDULE_START_DATE_NAME
    ValidateCommentsAreExcluded scheduleSheet, week1Content, week2Content, _
        week3Content, blankWeekContent
    ValidateTaskTable scheduleSheet

    If Not IsDate(scheduleStartDate.Value2) Then
        Err.Raise vbObjectError + 1000, "RollForwardThreeWeekSchedule", _
            "'" & SCHEDULE_START_DATE_NAME & "' does not contain a valid date."
    End If

    currentStartDate = DateValue(scheduleStartDate.Value2)
    newStartDate = currentStartDate + WEEK_SHIFT_DAYS
    confirmationText = "This will roll the three-week schedule forward."
    confirmationText = confirmationText & vbCrLf & vbCrLf & _
        "Current Week 1: " & Format(currentStartDate, "mm/dd/yy") & " - " & _
        Format(currentStartDate + DAYS_SHOWN_PER_WEEK - 1, "mm/dd/yy")
    confirmationText = confirmationText & vbCrLf & "New Week 1: " & _
        Format(newStartDate, "mm/dd/yy") & " - " & _
        Format(newStartDate + DAYS_SHOWN_PER_WEEK - 1, "mm/dd/yy")
    confirmationText = confirmationText & vbCrLf & vbCrLf & _
        "The macro records completed tasks, shifts Weeks 2 and 3, " & _
        "creates a blank Week 3, and updates all schedule dates."
    confirmationText = confirmationText & vbCrLf & vbCrLf & _
        "The Comments column is preserved. Excel Undo cannot reverse this." & _
        vbCrLf & vbCrLf & "Continue?"
    response = MsgBox(confirmationText, _
        vbYesNo + vbQuestion + vbDefaultButton2, "Roll Schedule Forward")
    If response <> vbYes Then Exit Sub

    oldCalculation = Application.Calculation
    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents
    oldDisplayAlerts = Application.DisplayAlerts
    oldStatusBar = Application.StatusBar
    statesCaptured = True
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
    Application.StatusBar = "Updating the three-week schedule..."

    Application.CalculateFull
    completedTaskCount = StampCompletedTasks(scheduleSheet)
    week2Content.Copy Destination:=week1Content
    week3Content.Copy Destination:=week2Content
    blankWeekContent.Copy Destination:=week3Content
    scheduleStartDate.Value2 = newStartDate
    WriteSequentialDates week1Dates, newStartDate
    WriteSequentialDates week2Dates, newStartDate + WEEK_SHIFT_DAYS
    WriteSequentialDates week3Dates, newStartDate + (WEEK_SHIFT_DAYS * 2)
    UpdateOptionalWeekHeader WEEK1_HEADER_NAME, newStartDate
    UpdateOptionalWeekHeader WEEK2_HEADER_NAME, newStartDate + WEEK_SHIFT_DAYS
    UpdateOptionalWeekHeader WEEK3_HEADER_NAME, _
        newStartDate + (WEEK_SHIFT_DAYS * 2)
    Application.CalculateFull

    MsgBox "The schedule was rolled forward successfully." & vbCrLf & _
        "New Week 1 begins: " & Format(newStartDate, "dddd, mmmm d, yyyy") & _
        vbCrLf & "Tasks newly marked completed: " & completedTaskCount, _
        vbInformation, "Schedule Updated"

CleanExit:
    Application.CutCopyMode = False
    If statesCaptured Then
        Application.Calculation = oldCalculation
        Application.EnableEvents = oldEnableEvents
        Application.DisplayAlerts = oldDisplayAlerts
        Application.ScreenUpdating = oldScreenUpdating
        Application.StatusBar = oldStatusBar
    End If
    Exit Sub

UpdateFailed:
    MsgBox "The schedule could not be updated." & vbCrLf & vbCrLf & _
        "Error " & Err.Number & ":" & vbCrLf & Err.Description, _
        vbCritical, "Schedule Update Failed"
    Resume CleanExit
End Sub

Private Function StampCompletedTasks(ByVal scheduleSheet As Worksheet) As Long
    Dim taskTable As ListObject
    Dim taskColumn As ListColumn, remainingColumn As ListColumn
    Dim commentsColumn As ListColumn
    Dim rowIndex As Long, taskName As String, existingComment As String
    Dim remainingValue As Variant, completionStamp As String
    Dim commentsCell As Range, stampedCount As Long

    On Error GoTo CompletionError
    Set taskTable = scheduleSheet.ListObjects(TASK_TABLE_NAME)
    If taskTable.DataBodyRange Is Nothing Then Exit Function
    Set taskColumn = taskTable.ListColumns(TASK_COLUMN_NAME)
    Set remainingColumn = taskTable.ListColumns(REMAINING_COLUMN_NAME)
    Set commentsColumn = taskTable.ListColumns(COMMENTS_COLUMN_NAME)
    completionStamp = Format(Date, "mm/dd/yy") & " completed"

    For rowIndex = 1 To taskTable.ListRows.Count
        taskName = Trim$(CStr(taskColumn.DataBodyRange.Cells(rowIndex, 1).Value2))
        remainingValue = remainingColumn.DataBodyRange.Cells(rowIndex, 1).Value2
        Set commentsCell = commentsColumn.DataBodyRange.Cells(rowIndex, 1)
        If Len(taskName) > 0 And Not IsError(remainingValue) Then
            If Len(Trim$(CStr(remainingValue))) > 0 And IsNumeric(remainingValue) Then
                If CDbl(remainingValue) = 0 Then
                    existingComment = Trim$(CStr(commentsCell.Value2))
                    If Not HasCompletionStamp(existingComment) Then
                        If Len(existingComment) > 0 Then
                            commentsCell.Value2 = existingComment & vbLf & completionStamp
                        Else
                            commentsCell.Value2 = completionStamp
                        End If
                        commentsCell.WrapText = True
                        stampedCount = stampedCount + 1
                    End If
                End If
            End If
        End If
    Next rowIndex
    StampCompletedTasks = stampedCount
    Exit Function

CompletionError:
    Err.Raise vbObjectError + 1010, "StampCompletedTasks", _
        "The completion-status check failed. Original error: " & Err.Description
End Function

Private Function HasCompletionStamp(ByVal commentsText As String) As Boolean
    'Like avoids the Windows-only VBScript.RegExp dependency.
    HasCompletionStamp = (LCase$(commentsText) Like _
        "*##/##/##[ ]completed*")
End Function

Private Sub WriteSequentialDates(ByVal dateRange As Range, ByVal firstDate As Date)
    Dim dateCell As Range, dayOffset As Long
    For Each dateCell In dateRange.Cells
        dateCell.Value2 = firstDate + dayOffset
        dayOffset = dayOffset + 1
    Next dateCell
End Sub

Private Sub UpdateOptionalWeekHeader(ByVal headerRangeName As String, _
    ByVal firstDate As Date)
    Dim headerRange As Range
    Set headerRange = GetNamedRange(headerRangeName)
    If headerRange Is Nothing Then Exit Sub
    If Not headerRange.Parent Is ThisWorkbook.Worksheets(SCHEDULE_SHEET_NAME) Then
        Err.Raise vbObjectError + 1035, "UpdateOptionalWeekHeader", _
            "'" & headerRangeName & "' must be on the Schedule worksheet."
    End If
    headerRange.Value2 = "Week of " & Format(firstDate, "mm/dd/yy") & " - " & _
        Format(firstDate + DAYS_SHOWN_PER_WEEK - 1, "mm/dd/yy")
End Sub

Private Sub ValidateWeeklyContentRanges(ByVal scheduleSheet As Worksheet, _
    ByVal week1 As Range, ByVal week2 As Range, ByVal week3 As Range, _
    ByVal blankWeek As Range)
    If week1.Areas.Count > 1 Or week2.Areas.Count > 1 Or _
        week3.Areas.Count > 1 Or blankWeek.Areas.Count > 1 Then
        Err.Raise vbObjectError + 1020, "ValidateWeeklyContentRanges", _
            "Each weekly content range must be contiguous."
    End If
    If Not week1.Parent Is scheduleSheet Or Not week2.Parent Is scheduleSheet Or _
        Not week3.Parent Is scheduleSheet Or Not blankWeek.Parent Is scheduleSheet Then
        Err.Raise vbObjectError + 1021, "ValidateWeeklyContentRanges", _
            "All weekly content ranges must be on the Schedule worksheet."
    End If
    If week1.Rows.Count <> week2.Rows.Count Or _
        week1.Columns.Count <> week2.Columns.Count Or _
        week1.Rows.Count <> week3.Rows.Count Or _
        week1.Columns.Count <> week3.Columns.Count Or _
        week1.Rows.Count <> blankWeek.Rows.Count Or _
        week1.Columns.Count <> blankWeek.Columns.Count Then
        Err.Raise vbObjectError + 1022, "ValidateWeeklyContentRanges", _
            "All weekly content ranges must have identical dimensions."
    End If
End Sub

Private Sub ValidateDateRange(ByVal scheduleSheet As Worksheet, _
    ByVal dateRange As Range, ByVal rangeName As String)
    If dateRange.Areas.Count > 1 Or Not dateRange.Parent Is scheduleSheet Then
        Err.Raise vbObjectError + 1030, "ValidateDateRange", _
            "'" & rangeName & "' must be contiguous and on the Schedule worksheet."
    End If
    If dateRange.Cells.CountLarge <> DAYS_SHOWN_PER_WEEK Then
        Err.Raise vbObjectError + 1031, "ValidateDateRange", _
            "'" & rangeName & "' must contain exactly " & DAYS_SHOWN_PER_WEEK & " cells."
    End If
End Sub

Private Sub ValidateSingleCell(ByVal scheduleSheet As Worksheet, _
    ByVal target As Range, ByVal rangeName As String)
    If target.Cells.CountLarge <> 1 Or Not target.Parent Is scheduleSheet Then
        Err.Raise vbObjectError + 1032, "ValidateSingleCell", _
            "'" & rangeName & "' must be one cell on the Schedule worksheet."
    End If
End Sub

Private Sub ValidateTaskTable(ByVal scheduleSheet As Worksheet)
    Dim taskTable As ListObject, commentsCell As Range
    Dim taskColumn As ListColumn, remainingColumn As ListColumn
    Dim commentsColumn As ListColumn
    On Error GoTo InvalidTable
    Set taskTable = scheduleSheet.ListObjects(TASK_TABLE_NAME)
    Set taskColumn = taskTable.ListColumns(TASK_COLUMN_NAME)
    Set remainingColumn = taskTable.ListColumns(REMAINING_COLUMN_NAME)
    Set commentsColumn = taskTable.ListColumns(COMMENTS_COLUMN_NAME)
    If taskTable.DataBodyRange Is Nothing Then Exit Sub
    For Each commentsCell In commentsColumn.DataBodyRange
        If commentsCell.HasFormula Or IsError(commentsCell.Value) Then
            Err.Raise vbObjectError + 1005, "ValidateTaskTable", _
                "Comments cells must contain manually editable values, not formulas or errors."
        End If
    Next commentsCell
    Exit Sub
InvalidTable:
    Err.Raise vbObjectError + 1006, "ValidateTaskTable", _
        "Verify the TasksTable and its Task, Remaining Items, and Comments columns. " & _
        "Original error: " & Err.Description
End Sub

Private Sub ValidateCommentsAreExcluded(ByVal scheduleSheet As Worksheet, _
    ByVal week1 As Range, ByVal week2 As Range, ByVal week3 As Range, _
    ByVal blankWeek As Range)
    Dim commentsRange As Range
    Set commentsRange = scheduleSheet.ListObjects(TASK_TABLE_NAME) _
        .ListColumns(COMMENTS_COLUMN_NAME).Range
    If RangesIntersect(week1, commentsRange) Or _
        RangesIntersect(week2, commentsRange) Or _
        RangesIntersect(week3, commentsRange) Or _
        RangesIntersect(blankWeek, commentsRange) Then
        Err.Raise vbObjectError + 1040, "ValidateCommentsAreExcluded", _
            "The Comments column must be excluded from every weekly content range."
    End If
End Sub

Private Function RangesIntersect(ByVal firstRange As Range, _
    ByVal secondRange As Range) As Boolean
    If Not firstRange.Parent Is secondRange.Parent Then Exit Function
    RangesIntersect = Not Application.Intersect(firstRange, secondRange) Is Nothing
End Function

Private Function RequireNamedRange(ByVal rangeName As String) As Range
    Set RequireNamedRange = GetNamedRange(rangeName)
    If RequireNamedRange Is Nothing Then
        Err.Raise vbObjectError + 1050, "RequireNamedRange", _
            "The required named range '" & rangeName & "' could not be found."
    End If
End Function

Private Function GetNamedRange(ByVal rangeName As String) As Range
    Dim worksheetItem As Worksheet
    On Error Resume Next
    Set GetNamedRange = ThisWorkbook.Names(rangeName).RefersToRange
    On Error GoTo 0
    If Not GetNamedRange Is Nothing Then Exit Function
    For Each worksheetItem In ThisWorkbook.Worksheets
        On Error Resume Next
        Set GetNamedRange = worksheetItem.Range(rangeName)
        On Error GoTo 0
        If Not GetNamedRange Is Nothing Then Exit Function
    Next worksheetItem
End Function
