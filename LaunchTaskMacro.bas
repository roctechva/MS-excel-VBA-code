Attribute VB_Name = "LaunchTaskMacro"
Option Explicit

' =====================================================
' CORE LAUNCHER
' =====================================================
Sub LaunchTask(taskID As String)

    Dim wsItems As Worksheet, wsLog As Worksheet
    Dim lastRow As Long, i As Long, logRow As Long
    Dim itemType As String, path As String, status As String
    Dim errMsg As String, itemName As String, ext As String
    Dim successCount As Long, failCount As Long
    Dim excelExe As String

    ' Full path to excel.exe avoids PATH resolution failures
    excelExe = """" & Application.Path & "\excel.exe"""

    Set wsItems = ThisWorkbook.Sheets("Task Items")
    Set wsLog = ThisWorkbook.Sheets("Log")

    lastRow = wsItems.Cells(wsItems.Rows.Count, "A").End(xlUp).Row

    For i = 4 To lastRow

        If wsItems.Cells(i, 1).Value = taskID And _
           UCase(wsItems.Cells(i, 5).Value) = "YES" Then

            itemType = UCase(wsItems.Cells(i, 3).Value)
            path = Trim(wsItems.Cells(i, 4).Value)
            itemName = wsItems.Cells(i, 2).Value

            status = "SUCCESS"
            errMsg = ""

            On Error Resume Next

            Select Case itemType

            Case "FILE"

                If Dir(path) <> "" Then

                    ext = LCase(Mid(path, InStrRev(path, ".") + 1))

                    If ext = "xlsx" Or ext = "xlsm" Or ext = "xls" Or ext = "xlsb" Then
                        ' /x forces Excel to open in a NEW isolated instance.
                        ' Without /x, Excel reuses the existing instance so a crash
                        ' or freeze in one file kills every open workbook.
                        Shell excelExe & " /x """ & path & """", vbNormalFocus
                    Else
                        Shell "cmd /c start """" """ & path & """", vbNormalFocus
                    End If

                    If Err.Number <> 0 Then
                        status = "FAILED"
                        errMsg = Err.Description
                    End If

                Else
                    status = "FAILED"
                    errMsg = "File not found"
                End If

            Case "WEBSITE"

                If InStr(1, path, "http", vbTextCompare) = 0 Then
                    path = "https://" & path
                End If

                Shell "cmd /c start """" """ & path & """", vbNormalFocus

            Case "APP"

                Shell path, vbNormalFocus

                If Err.Number <> 0 Then
                    status = "FAILED"
                    errMsg = Err.Description
                End If

            End Select

            On Error GoTo 0

            Application.Wait Now + TimeValue("00:00:01")

            logRow = wsLog.Cells(wsLog.Rows.Count, "A").End(xlUp).Row + 1

            wsLog.Cells(logRow, 1).Value = Now
            wsLog.Cells(logRow, 2).Value = taskID
            wsLog.Cells(logRow, 3).Value = itemName
            wsLog.Cells(logRow, 4).Value = itemType
            wsLog.Cells(logRow, 5).Value = path
            wsLog.Cells(logRow, 6).Value = status
            wsLog.Cells(logRow, 7).Value = errMsg

            If status = "SUCCESS" Then
                wsLog.Cells(logRow, 6).Font.Color = vbGreen
                successCount = successCount + 1
            Else
                wsLog.Cells(logRow, 6).Font.Color = vbRed
                failCount = failCount + 1
            End If

            wsItems.Cells(i, 7).Value = status

        End If

    Next i

    MsgBox "Task " & taskID & vbCrLf & _
           "Success: " & successCount & vbCrLf & _
           "Failed: " & failCount, vbInformation

End Sub

' =====================================================
' DYNAMIC BUTTON HANDLER
' =====================================================
Sub LaunchSelectedTask()

    Dim ws As Worksheet
    Dim taskID As String
    Dim clickedRow As Long

    Set ws = Sheets("Tasks")

    clickedRow = ws.Shapes(Application.Caller).TopLeftCell.Row
    taskID = ws.Cells(clickedRow, 1).Value

    If taskID = "" Then
        MsgBox "No Task ID found.", vbExclamation
        Exit Sub
    End If

    Call LaunchTask(taskID)

End Sub

' =====================================================
' ADD NEW TASK (UPDATED WITH BUTTON + ALIGNMENT)
' =====================================================
Sub AddNewTask()

    Dim ws As Worksheet
    Dim lastRow As Long, nextNum As Long
    Dim newID As String
    Dim btn As Shape
    Dim btnCell As Range
    Dim isEvenRow As Boolean

    Set ws = Sheets("Tasks")

    ' =========================
    ' FIND LAST ROW
    ' =========================
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    If lastRow < 4 Then
        nextNum = 1
    Else
        nextNum = Val(Mid(ws.Cells(lastRow, 1).Value, 2)) + 1
    End If

    newID = "T" & Format(nextNum, "000")

    ' =========================
    ' CREATE NEW TASK
    ' =========================
    ws.Cells(lastRow + 1, 1).Value = newID
    ws.Cells(lastRow + 1, 2).Value = "New Task"
    ws.Cells(lastRow + 1, 3).Value = "Update description"

    ' Copy formula (Column D)
    If lastRow >= 4 Then
        ws.Cells(lastRow, 4).Copy
        ws.Cells(lastRow + 1, 4).PasteSpecial xlPasteFormulas
        Application.CutCopyMode = False
    End If

    ' =========================
    ' BUTTON TARGET CELL
    ' =========================
    Set btnCell = ws.Cells(lastRow + 1, 5)

    ' =========================
    ' CREATE BUTTON
    ' =========================
    Set btn = ws.Shapes.AddShape(msoShapeRoundedRectangle, _
        btnCell.Left + 2, btnCell.Top + 2, _
        btnCell.Width - 4, btnCell.Height - 4)

    ' =========================
    ' ALTERNATING COLOR LOGIC
    ' =========================
    isEvenRow = ((lastRow + 1) Mod 2 = 0)

    With btn

        ' TEXT
        .TextFrame2.TextRange.Text = "Launch"

        ' FONT
        With .TextFrame2.TextRange.Font
            .Size = 9
            .Bold = msoTrue
            .Fill.ForeColor.RGB = RGB(255, 255, 255)
        End With

        ' CENTER TEXT
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter

        ' ALTERNATING COLORS
        If isEvenRow Then
            .Fill.ForeColor.RGB = RGB(0, 102, 204)   ' Blue
        Else
            .Fill.ForeColor.RGB = RGB(0, 153, 76)    ' Green
        End If

        .Line.Visible = msoFalse

        ' ASSIGN MACRO
        .OnAction = "LaunchSelectedTask"

        ' LOCK TO CELL
        .Placement = xlMoveAndSize

    End With

    MsgBox "New Task + Button Created: " & newID, vbInformation

End Sub

' =====================================================
' CLEAR LOG
' =====================================================
Sub ClearLog()

    Dim ws As Worksheet
    Dim response As VbMsgBoxResult

    Set ws = Sheets("Log")

    response = MsgBox("Clear all logs?", vbYesNo + vbQuestion)

    If response = vbYes Then
        ws.Rows("4:" & ws.Rows.Count).ClearContents
    End If

End Sub
