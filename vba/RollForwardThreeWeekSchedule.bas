Attribute VB_Name = "RollForwardThreeWeekSchedule"
Option Explicit

' Fixed layout for the three-week schedule.
Private Const SCHEDULE_SHEET_NAME As String = "Schedule"
Private Const FIRST_ACTIVITY_ROW As Long = 10
Private Const LAST_ACTIVITY_ROW As Long = 29
Private Const ACTIVITY_COLUMN As Long = 1       'A
Private Const WEEK1_FIRST_COLUMN As Long = 3    'C
Private Const WEEK2_FIRST_COLUMN As Long = 10   'J
Private Const WEEK3_FIRST_COLUMN As Long = 17   'Q
Private Const COMMENTS_COLUMN As Long = 26      'Z
Private Const DATE_ROW As Long = 9
Private Const DAYS_SHOWN_PER_WEEK As Long = 7

Public Sub RollForwardThreeWeekSchedule()
    Dim scheduleSheet As Worksheet
    Dim week1Content As Range, week2Content As Range, week3Content As Range
    Dim week1Dates As Range, week2Dates As Range, week3Dates As Range
    Dim oldCalculation As XlCalculation
    Dim oldScreenUpdating As Boolean, oldEnableEvents As Boolean
    Dim oldDisplayAlerts As Boolean, statesCaptured As Boolean
    Dim oldStatusBar As Variant
    Dim currentStartDate As Date, newStartDate As Date
    Dim completedMarkCount As Long, response As VbMsgBoxResult
    Dim confirmationText As String

    On Error GoTo UpdateFailed

    Set scheduleSheet = ThisWorkbook.Worksheets(SCHEDULE_SHEET_NAME)
    Set week1Content = WeeklyContentRange(scheduleSheet, WEEK1_FIRST_COLUMN)
    Set week2Content = WeeklyContentRange(scheduleSheet, WEEK2_FIRST_COLUMN)
    Set week3Content = WeeklyContentRange(scheduleSheet, WEEK3_FIRST_COLUMN)
    Set week1Dates = WeeklyDateRange(scheduleSheet, WEEK1_FIRST_COLUMN)
    Set week2Dates = WeeklyDateRange(scheduleSheet, WEEK2_FIRST_COLUMN)
    Set week3Dates = WeeklyDateRange(scheduleSheet, WEEK3_FIRST_COLUMN)

    ValidateWeek1Dates week1Dates

    currentStartDate = DateValue(week1Dates.Cells(1, 1).Value2)
    newStartDate = currentStartDate + DAYS_SHOWN_PER_WEEK
    confirmationText = "This will roll the three-week schedule forward."
    confirmationText = confirmationText & vbCrLf & vbCrLf & _
        "Current Week 1: " & Format(currentStartDate, "mm/dd/yy") & " - " & _
        Format(currentStartDate + DAYS_SHOWN_PER_WEEK - 1, "mm/dd/yy")
    confirmationText = confirmationText & vbCrLf & "New Week 1: " & _
        Format(newStartDate, "mm/dd/yy") & " - " & _
        Format(newStartDate + DAYS_SHOWN_PER_WEEK - 1, "mm/dd/yy")
    confirmationText = confirmationText & vbCrLf & vbCrLf & _
        "X marks in Week 1 will be recorded in Comments. Week 2 will move " & _
        "to Week 1, Week 3 will move to Week 2, and entered values will be " & _
        "cleared from the new Week 3."
    confirmationText = confirmationText & vbCrLf & vbCrLf & _
        "Columns A, B, X, Y, and Z will remain in place. Formulas and " & _
        "formatting will be retained. Excel Undo cannot reverse this." & _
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
    completedMarkCount = StampCompletedActivities(scheduleSheet, week1Dates)
    week2Content.Copy Destination:=week1Content
    week3Content.Copy Destination:=week2Content
    ClearEnteredValues week3Content
    WriteSequentialDates week1Dates, newStartDate
    WriteSequentialDates week2Dates, newStartDate + DAYS_SHOWN_PER_WEEK
    WriteSequentialDates week3Dates, newStartDate + (DAYS_SHOWN_PER_WEEK * 2)
    Application.CalculateFull

    MsgBox "The schedule was rolled forward successfully." & vbCrLf & _
        "New Week 1 begins: " & Format(newStartDate, "dddd, mmmm d, yyyy") & _
        vbCrLf & "Completion marks newly recorded: " & completedMarkCount, _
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

Private Function WeeklyContentRange(ByVal scheduleSheet As Worksheet, _
    ByVal firstColumn As Long) As Range
    Set WeeklyContentRange = scheduleSheet.Cells(FIRST_ACTIVITY_ROW, _
        firstColumn).Resize(LAST_ACTIVITY_ROW - FIRST_ACTIVITY_ROW + 1, _
        DAYS_SHOWN_PER_WEEK)
End Function

Private Function WeeklyDateRange(ByVal scheduleSheet As Worksheet, _
    ByVal firstColumn As Long) As Range
    Set WeeklyDateRange = scheduleSheet.Cells(DATE_ROW, firstColumn).Resize(1, _
        DAYS_SHOWN_PER_WEEK)
End Function

Private Sub ValidateWeek1Dates(ByVal week1Dates As Range)
    Dim dateCell As Range
    For Each dateCell In week1Dates.Cells
        If Not IsDate(dateCell.Value2) Then
            Err.Raise vbObjectError + 1000, _
                "RollForwardThreeWeekSchedule", "Cell " & _
                dateCell.Address(False, False) & _
                " does not contain a valid Week 1 date."
        End If
    Next dateCell
End Sub

Private Function StampCompletedActivities(ByVal scheduleSheet As Worksheet, _
    ByVal week1Dates As Range) As Long
    Dim activityRow As Long, dayOffset As Long, stampedCount As Long
    Dim activityName As String, completionStamp As String
    Dim commentsCell As Range, markValue As Variant

    For activityRow = FIRST_ACTIVITY_ROW To LAST_ACTIVITY_ROW
        activityName = Trim$(CStr(scheduleSheet.Cells(activityRow, _
            ACTIVITY_COLUMN).Value2))
        If Len(activityName) > 0 Then
            Set commentsCell = scheduleSheet.Cells(activityRow, COMMENTS_COLUMN)
            If commentsCell.HasFormula Or IsError(commentsCell.Value) Then
                Err.Raise vbObjectError + 1010, "StampCompletedActivities", _
                    "Cell " & commentsCell.Address(False, False) & _
                    " must be an editable Comments cell."
            End If
            For dayOffset = 0 To DAYS_SHOWN_PER_WEEK - 1
                markValue = scheduleSheet.Cells(activityRow, _
                    WEEK1_FIRST_COLUMN + dayOffset).Value2
                If Not IsError(markValue) Then
                    If UCase$(Trim$(CStr(markValue))) = "X" Then
                        completionStamp = Format( _
                            week1Dates.Cells(1, dayOffset + 1).Value2, _
                            "mm/dd/yy") & " completed"
                        If Not HasCompletionStamp(CStr(commentsCell.Value2), _
                            completionStamp) Then
                            AppendComment commentsCell, completionStamp
                            stampedCount = stampedCount + 1
                        End If
                    End If
                End If
            Next dayOffset
        End If
    Next activityRow
    StampCompletedActivities = stampedCount
End Function

Private Function HasCompletionStamp(ByVal commentsText As String, _
    ByVal completionStamp As String) As Boolean
    HasCompletionStamp = (InStr(1, commentsText, completionStamp, _
        vbTextCompare) > 0)
End Function

Private Sub AppendComment(ByVal commentsCell As Range, _
    ByVal completionStamp As String)
    Dim existingComment As String
    existingComment = Trim$(CStr(commentsCell.Value2))
    If Len(existingComment) > 0 Then
        commentsCell.Value2 = existingComment & vbLf & completionStamp
    Else
        commentsCell.Value2 = completionStamp
    End If
    commentsCell.WrapText = True
End Sub

Private Sub ClearEnteredValues(ByVal targetRange As Range)
    Dim constants As Range
    On Error Resume Next
    Set constants = targetRange.SpecialCells(xlCellTypeConstants)
    On Error GoTo 0
    If Not constants Is Nothing Then constants.ClearContents
End Sub

Private Sub WriteSequentialDates(ByVal dateRange As Range, _
    ByVal firstDate As Date)
    Dim dateCell As Range, dayOffset As Long
    For Each dateCell In dateRange.Cells
        dateCell.Value2 = firstDate + dayOffset
        dayOffset = dayOffset + 1
    Next dateCell
End Sub
