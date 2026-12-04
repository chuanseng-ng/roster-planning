Attribute VB_Name = "modBuilder"
Option Explicit

' Builds dist\PHRosterPlanner.xlsm from inside Excel, for PCs where PowerShell cannot be used.
' It does the same job as build\build.ps1. Guide: docs\build-in-excel.md
'
' How to use: open a blank workbook in Excel, press Alt+F11, choose File > Import File,
' pick this file, then run BuildPlanner (press F5 with the cursor inside it).
' This module is only a tool for building; it is not part of the finished workbook.

Private Const OUT_NAME As String = "PHRosterPlanner.xlsm"
Private Const MAX_COLS As Long = 60
Private Const APP_TITLE As String = "PH Roster Planner build"

Public Sub BuildPlanner()
    Dim repo As String
    Dim wb As Workbook
    Dim outPath As String
    Dim result As String
    Dim stage As String
    Dim errNum As Long
    Dim errText As String

    repo = PickRepoFolder()
    If Len(repo) = 0 Then
        Exit Sub
    End If
    If IsWorkbookOpen(OUT_NAME) Then
        MsgBox OUT_NAME & " is open. Close it and run BuildPlanner again.", vbExclamation, APP_TITLE
        Exit Sub
    End If

    On Error GoTo Fail
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    stage = "creating the workbook"
    Set wb = Workbooks.Add(xlWBATWorksheet)
    SetupSheets wb

    stage = "writing the headers"
    WriteHeader wb.Worksheets("Settings"), Array("Key", "Value")
    WriteHeader wb.Worksheets("Staff"), Array("Name", "Senior", "Role", "Cannot do", "Two nights then two off", "Night-off-night-off", "Not on weekdays", "Not on holidays")
    WriteHeader wb.Worksheets("Holidays"), Array("Holiday name", "Date", "Added")
    WriteHeader wb.Worksheets("LastYear"), Array("Holiday name", "Date", "Staff name", "Slot")
    WriteHeader wb.Worksheets("Leave"), Array("Staff name", "From date", "To date", "Shift")
    WriteHeader wb.Worksheets("Roster"), Array("Holiday", "Date", "Day 1", "Day 2", "Evening", "Night 1", "Night 2", "Standby D/E", "Standby N")
    WriteHeader wb.Worksheets("Review"), Array("Date", "Group", "Slot", "Rule not met", "Reason", "Candidates", "Approve")
    WriteHeader wb.Worksheets("Summary"), Array("Staff name", "Active slots", "Eligible dates", "Ratio", "Standby slots")
    WriteHeader wb.Worksheets("Approvals"), Array("Date", "Slot", "Staff name", "Rules broken")

    stage = "loading the sample data from fixtures\normal_year"
    LoadSettings wb.Worksheets("Settings"), repo & "\fixtures\normal_year\settings.csv"
    LoadTable wb.Worksheets("Staff"), repo & "\fixtures\normal_year\staff.csv", 8, 0, 0
    LoadTable wb.Worksheets("Holidays"), repo & "\fixtures\normal_year\holidays.csv", 3, 2, 0
    LoadTable wb.Worksheets("LastYear"), repo & "\fixtures\normal_year\lastyear.csv", 4, 2, 0
    LoadTable wb.Worksheets("Leave"), repo & "\fixtures\normal_year\leave.csv", 4, 2, 3
    wb.Worksheets("Holidays").Cells(1, 5).NumberFormat = "@"
    wb.Worksheets("Holidays").Cells(1, 5).Value2 = "Sample dates - verify against MOM"

    stage = "loading the Test sheet from fixtures\testsheet.csv"
    LoadTestSheet wb.Worksheets("Test"), repo & "\fixtures\testsheet.csv"

    stage = "importing the VBA modules (this needs 'Trust access to the VBA project object model' to be ticked)"
    ImportModules wb, repo & "\src\vba"

    stage = "formatting the sheets"
    FormatSheets wb

    stage = "adding the buttons"
    AddButton wb.Worksheets("Settings"), "D2", 130, 24, "Generate roster", "modMain.GenerateRoster"
    AddButton wb.Worksheets("Settings"), "D4", 130, 24, "Start new year", "modMain.StartNewYear"
    AddButton wb.Worksheets("Settings"), "D6", 130, 24, "Run self-test", "modMain.RunSelfTest"
    AddButton wb.Worksheets("Holidays"), "E3", 150, 24, "Expand long weekends", "modMain.ExpandLongWeekends"
    AddButton wb.Worksheets("Review"), "K1", 130, 24, "Apply approvals", "modMain.ApplyApprovals"

    stage = "adding the sheet notes"
    AddNotes wb
    wb.Worksheets("Settings").Activate
    wb.Worksheets("Approvals").Visible = xlSheetHidden
    wb.Worksheets("Test").Visible = xlSheetHidden

    stage = "saving the workbook"
    outPath = SaveBuilt(wb, repo)

    stage = "running the self-test (if a compile error appears, note the highlighted line)"
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    result = CStr(Application.Run("'" & wb.Name & "'!modSelfTest.SelfTestSilent"))

    If Left$(result, 4) = "PASS" Then
        MsgBox "Built " & outPath & vbLf & vbLf & "Self-test: " & result, vbInformation, APP_TITLE
    Else
        MsgBox "Built " & outPath & vbLf & vbLf & "The self-test did not pass:" & vbLf & Left$(result, 800), vbExclamation, APP_TITLE
    End If
    Exit Sub

Fail:
    errNum = Err.Number
    errText = Err.Description
    CloseIfUnsaved wb
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    MsgBox "The build stopped while " & stage & "." & vbLf & vbLf & "Error " & CStr(errNum) & ": " & errText, vbCritical, APP_TITLE
End Sub

' After a failed build, closes the half-built workbook if it was never saved.
' A workbook that was saved (the build got as far as the self-test) is left open.
Private Sub CloseIfUnsaved(ByVal wb As Workbook)
    On Error Resume Next
    If Not wb Is Nothing Then
        If Len(wb.Path) = 0 Then
            wb.Close False
        End If
    End If
    On Error GoTo 0
End Sub

' ------------------------------------------------------------------ folders and files

Private Function PickRepoFolder() As String
    Dim fd As Object
    Dim chosen As String

    PickRepoFolder = ""
    ' 4 = msoFileDialogFolderPicker
    Set fd = Application.FileDialog(4)
    fd.Title = "Select the roster-planning folder (the one that contains src, fixtures and build)"
    fd.AllowMultiSelect = False
    If fd.Show <> -1 Then
        Exit Function
    End If
    chosen = CStr(fd.SelectedItems(1))
    If Right$(chosen, 1) = "\" Then
        chosen = Left$(chosen, Len(chosen) - 1)
    End If
    If Not FileExists(chosen & "\fixtures\testsheet.csv") Then
        MsgBox "That folder does not contain fixtures\testsheet.csv." & vbLf & "Pick the top folder of the repository.", vbExclamation, APP_TITLE
        Exit Function
    End If
    If Not FileExists(chosen & "\src\vba\modMain.bas") Then
        MsgBox "That folder does not contain src\vba\modMain.bas." & vbLf & "Pick the top folder of the repository.", vbExclamation, APP_TITLE
        Exit Function
    End If
    PickRepoFolder = chosen
End Function

Private Function FileExists(ByVal filePath As String) As Boolean
    Dim found As String

    FileExists = False
    found = ""
    On Error Resume Next
    found = Dir(filePath)
    On Error GoTo 0
    If Len(found) > 0 Then
        FileExists = True
    End If
End Function

Private Function FolderExists(ByVal folderPath As String) As Boolean
    Dim found As String

    FolderExists = False
    found = ""
    On Error Resume Next
    found = Dir(folderPath, vbDirectory)
    On Error GoTo 0
    If Len(found) > 0 Then
        FolderExists = True
    End If
End Function

Private Function IsWorkbookOpen(ByVal bookName As String) As Boolean
    Dim openBook As Workbook

    IsWorkbookOpen = False
    For Each openBook In Application.Workbooks
        If StrComp(openBook.Name, bookName, vbTextCompare) = 0 Then
            IsWorkbookOpen = True
        End If
    Next openBook
End Function

Private Function ReadTextFile(ByVal filePath As String) As String
    Dim fileNo As Long
    Dim byteCount As Long
    Dim fileBytes() As Byte

    ReadTextFile = ""
    fileNo = FreeFile
    Open filePath For Binary Access Read Shared As #fileNo
    byteCount = LOF(fileNo)
    If byteCount > 0 Then
        ReDim fileBytes(0 To byteCount - 1)
        Get #fileNo, , fileBytes
        ReadTextFile = StrConv(fileBytes, vbUnicode)
    End If
    Close #fileNo
    ' drop a UTF-8 byte order mark, which some editors add when a file is re-saved
    If Len(ReadTextFile) >= 3 Then
        If Left$(ReadTextFile, 3) = Chr$(239) & Chr$(187) & Chr$(191) Then
            ReadTextFile = Mid$(ReadTextFile, 4)
        End If
    End If
End Function

' Reads a CSV file into csvRows(1 To rowCount, 1 To MAX_COLS). Blank lines are skipped.
' Returns the number of rows; colCount is the widest row.
Private Function ReadCsv(ByVal filePath As String, ByRef csvRows() As String, ByRef colCount As Long) As Long
    Dim fileText As String
    Dim fileLines() As String
    Dim fields() As String
    Dim i As Long
    Dim c As Long
    Dim n As Long
    Dim lineCount As Long
    Dim rowNo As Long

    ReadCsv = 0
    colCount = 0
    fileText = ReadTextFile(filePath)
    fileText = Replace(fileText, vbCr, "")
    If Len(fileText) = 0 Then
        Exit Function
    End If
    fileLines = Split(fileText, vbLf)

    lineCount = 0
    For i = LBound(fileLines) To UBound(fileLines)
        If Len(fileLines(i)) > 0 Then
            lineCount = lineCount + 1
        End If
    Next i
    If lineCount = 0 Then
        Exit Function
    End If

    ReDim csvRows(1 To lineCount, 1 To MAX_COLS)
    rowNo = 0
    For i = LBound(fileLines) To UBound(fileLines)
        If Len(fileLines(i)) > 0 Then
            rowNo = rowNo + 1
            n = ParseCsvLine(fileLines(i), fields)
            If n > colCount Then
                colCount = n
            End If
            For c = 1 To n
                csvRows(rowNo, c) = fields(c)
            Next c
        End If
    Next i
    ReadCsv = lineCount
End Function

' Splits one CSV line into fields(1 To MAX_COLS). Handles quoted fields and doubled quotes.
Private Function ParseCsvLine(ByVal lineText As String, ByRef fields() As String) As Long
    Dim i As Long
    Dim n As Long
    Dim ch As String
    Dim nextCh As String
    Dim cur As String
    Dim inQuotes As Boolean

    ReDim fields(1 To MAX_COLS)
    n = 0
    cur = ""
    inQuotes = False
    i = 1
    Do While i <= Len(lineText)
        ch = Mid$(lineText, i, 1)
        If inQuotes Then
            If ch = """" Then
                nextCh = ""
                If i < Len(lineText) Then
                    nextCh = Mid$(lineText, i + 1, 1)
                End If
                If nextCh = """" Then
                    cur = cur & """"
                    i = i + 1
                Else
                    inQuotes = False
                End If
            Else
                cur = cur & ch
            End If
        Else
            If ch = """" Then
                inQuotes = True
            ElseIf ch = "," Then
                n = n + 1
                If n > MAX_COLS Then
                    Err.Raise vbObjectError + 513, APP_TITLE, "A CSV line has more than " & CStr(MAX_COLS) & " columns."
                End If
                fields(n) = cur
                cur = ""
            Else
                cur = cur & ch
            End If
        End If
        i = i + 1
    Loop
    n = n + 1
    If n > MAX_COLS Then
        Err.Raise vbObjectError + 513, APP_TITLE, "A CSV line has more than " & CStr(MAX_COLS) & " columns."
    End If
    fields(n) = cur
    ParseCsvLine = n
End Function

Private Function SerialFromIsoText(ByVal isoText As String) As Long
    Dim t As String

    t = Trim$(isoText)
    SerialFromIsoText = CLng(DateSerial(CLng(Left$(t, 4)), CLng(Mid$(t, 6, 2)), CLng(Right$(t, 2))))
End Function

' ------------------------------------------------------------------ sheets

Private Sub SetupSheets(ByVal wb As Workbook)
    Dim sheetList As Variant
    Dim i As Long
    Dim ws As Worksheet

    sheetList = Array("Settings", "Staff", "Holidays", "LastYear", "Leave", "Roster", "Review", "Summary", "Approvals", "Test")
    wb.Worksheets(1).Name = CStr(sheetList(0))
    For i = 1 To UBound(sheetList)
        Set ws = wb.Worksheets.Add(, wb.Worksheets(wb.Worksheets.Count))
        ws.Name = CStr(sheetList(i))
    Next i
End Sub

Private Sub WriteHeader(ByVal ws As Worksheet, ByVal headers As Variant)
    Dim c As Long
    Dim n As Long

    n = UBound(headers) - LBound(headers) + 1
    For c = 1 To n
        ws.Cells(1, c).NumberFormat = "@"
        ws.Cells(1, c).Value2 = CStr(headers(LBound(headers) + c - 1))
    Next c
    ws.Range(ws.Cells(1, 1), ws.Cells(1, n)).Font.Bold = True
End Sub

' Settings rows 2 to 19: key in column A, value in column B, both as text.
Private Sub LoadSettings(ByVal ws As Worksheet, ByVal csvPath As String)
    Dim csvRows() As String
    Dim colCount As Long
    Dim rowCount As Long
    Dim r As Long
    Dim block() As Variant

    rowCount = ReadCsv(csvPath, csvRows, colCount)
    If rowCount <> 19 Then
        Err.Raise vbObjectError + 514, APP_TITLE, "settings.csv should hold a header and 18 keys but holds " & CStr(rowCount) & " lines."
    End If
    ws.Columns(1).NumberFormat = "@"
    ws.Columns(2).NumberFormat = "@"
    ReDim block(1 To 18, 1 To 2)
    For r = 1 To 18
        block(r, 1) = csvRows(r + 1, 1)
        ' The workbook ships with Seed blank, so each Generate roster gives a new shuffle.
        If csvRows(r + 1, 1) <> "Seed" Then
            block(r, 2) = csvRows(r + 1, 2)
        End If
    Next r
    ws.Range(ws.Cells(2, 1), ws.Cells(19, 2)).Value2 = block
End Sub

' Loads a CSV that has a header line into the sheet from row 2.
' dateCol1 and dateCol2 are column numbers holding yyyy-mm-dd dates (0 = none).
Private Sub LoadTable(ByVal ws As Worksheet, ByVal csvPath As String, ByVal colsWide As Long, ByVal dateCol1 As Long, ByVal dateCol2 As Long)
    Dim csvRows() As String
    Dim colCount As Long
    Dim rowCount As Long
    Dim dataCount As Long
    Dim r As Long
    Dim c As Long
    Dim t As String
    Dim isDateCol As Boolean
    Dim block() As Variant

    For c = 1 To colsWide
        If c = dateCol1 Or c = dateCol2 Then
            ws.Columns(c).NumberFormat = "yyyy-mm-dd"
        Else
            ws.Columns(c).NumberFormat = "@"
        End If
    Next c

    rowCount = ReadCsv(csvPath, csvRows, colCount)
    dataCount = rowCount - 1
    If dataCount < 1 Then
        Exit Sub
    End If

    ReDim block(1 To dataCount, 1 To colsWide)
    For r = 1 To dataCount
        For c = 1 To colsWide
            t = csvRows(r + 1, c)
            isDateCol = False
            If c = dateCol1 Or c = dateCol2 Then
                isDateCol = True
            End If
            If isDateCol Then
                If Len(Trim$(t)) > 0 Then
                    block(r, c) = SerialFromIsoText(t)
                End If
            Else
                If Len(t) > 0 Then
                    block(r, c) = t
                End If
            End If
        Next c
    Next r
    ws.Range(ws.Cells(2, 1), ws.Cells(dataCount + 1, colsWide)).Value2 = block
End Sub

' The Test sheet holds fixtures\testsheet.csv exactly as text, from cell A1, with no header.
Private Sub LoadTestSheet(ByVal ws As Worksheet, ByVal csvPath As String)
    Dim csvRows() As String
    Dim colCount As Long
    Dim rowCount As Long
    Dim r As Long
    Dim c As Long
    Dim block() As Variant

    ws.Cells.NumberFormat = "@"
    rowCount = ReadCsv(csvPath, csvRows, colCount)
    If rowCount < 1 Then
        Err.Raise vbObjectError + 515, APP_TITLE, "fixtures\testsheet.csv is empty."
    End If
    ReDim block(1 To rowCount, 1 To colCount)
    For r = 1 To rowCount
        For c = 1 To colCount
            If Len(csvRows(r, c)) > 0 Then
                block(r, c) = csvRows(r, c)
            End If
        Next c
    Next r
    ws.Range(ws.Cells(1, 1), ws.Cells(rowCount, colCount)).Value2 = block
End Sub

Private Sub ImportModules(ByVal wb As Workbook, ByVal vbaFolder As String)
    Dim fileName As String
    Dim moduleCount As Long

    moduleCount = 0
    fileName = Dir(vbaFolder & "\*.bas")
    Do While Len(fileName) > 0
        wb.VBProject.VBComponents.Import vbaFolder & "\" & fileName
        moduleCount = moduleCount + 1
        fileName = Dir()
    Loop
    If moduleCount = 0 Then
        Err.Raise vbObjectError + 516, APP_TITLE, "No .bas files were found in " & vbaFolder
    End If
End Sub

' Freezes the header row and fits the column widths on the visible sheets.
Private Sub FormatSheets(ByVal wb As Workbook)
    Dim sheetList As Variant
    Dim i As Long
    Dim ws As Worksheet

    sheetList = Array("Settings", "Staff", "Holidays", "LastYear", "Leave", "Roster", "Review", "Summary")
    wb.Activate
    For i = 0 To UBound(sheetList)
        Set ws = wb.Worksheets(CStr(sheetList(i)))
        ws.Activate
        FreezeTopRow
        ws.UsedRange.Columns.AutoFit
    Next i
End Sub

' Cosmetic only: a failure here must not stop the build.
Private Sub FreezeTopRow()
    On Error Resume Next
    ActiveWindow.FreezePanes = False
    ActiveWindow.SplitColumn = 0
    ActiveWindow.SplitRow = 1
    ActiveWindow.FreezePanes = True
    On Error GoTo 0
End Sub

Private Sub AddButton(ByVal ws As Worksheet, ByVal cellAddr As String, ByVal btnWidth As Long, ByVal btnHeight As Long, ByVal btnCaption As String, ByVal macroName As String)
    Dim anchor As Range
    Dim shp As Shape

    Set anchor = ws.Range(cellAddr)
    Set shp = ws.Shapes.AddFormControl(xlButtonControl, CLng(anchor.Left), CLng(anchor.Top), btnWidth, btnHeight)
    shp.OnAction = macroName
    shp.Placement = xlFreeFloating
    shp.TextFrame.Characters.Text = btnCaption
End Sub

Private Sub AddNotes(ByVal wb As Workbook)
    Dim sheetList As Variant
    Dim i As Long

    sheetList = Array("Settings", "Staff", "Holidays", "LastYear", "Leave", "Roster", "Review", "Summary", "Approvals", "Test")
    For i = 0 To UBound(sheetList)
        AddNote wb.Worksheets(CStr(sheetList(i))), NoteFor(CStr(sheetList(i)))
    Next i
End Sub

' Cosmetic only: a failure here must not stop the build.
Private Sub AddNote(ByVal ws As Worksheet, ByVal noteText As String)
    If Len(noteText) = 0 Then
        Exit Sub
    End If
    On Error Resume Next
    ws.Range("A1").AddComment noteText
    ws.Range("A1").Comment.Shape.TextFrame.AutoSize = True
    On Error GoTo 0
End Sub

' The note shown on cell A1 of each sheet. Keep the wording the same as in build.ps1.
Private Function NoteFor(ByVal sheetName As String) As String
    Select Case sheetName
        Case "Settings"
            NoteFor = "SETTINGS (input)" & vbLf & "The roster year, how many slots of each kind" & vbLf & "each date needs, which rules are on (Y/N)," & vbLf & "and the most active dates per person a year." & vbLf & "Seed: blank = new shuffle each time." & vbLf & "Buttons: Generate roster, Start new year," & vbLf & "Run self-test."
        Case "Staff"
            NoteFor = "STAFF (input)" & vbLf & "One row per person." & vbLf & "Senior: Y or N." & vbLf & "Role: comma-separated list; include" & vbLf & "Special Coag for special coag staff." & vbLf & "Cannot do: shifts the person never works" & vbLf & "(Day, Evening, Night; comma-separated)." & vbLf & "Two nights then two off / Night-off-night-off:" & vbLf & "Y to allow that night pattern." & vbLf & "Not on weekdays: e.g. Sat, Sun." & vbLf & "Not on holidays: holiday names."
        Case "Holidays"
            NoteFor = "HOLIDAYS (input)" & vbLf & "One row per public-holiday date in the" & vbLf & "Settings year. Expand long weekends adds the" & vbLf & "neighbouring Saturday, Sunday or Monday;" & vbLf & "added rows are marked Y and can be edited" & vbLf & "or deleted."
        Case "LastYear"
            NoteFor = "LASTYEAR (input)" & vbLf & "Who was rostered on each holiday last year." & vbLf & "Anyone in an active slot (Day, Evening, Night)" & vbLf & "is exempt from active slots on the same" & vbLf & "holiday this year; standby does not count." & vbLf & "Start new year fills this from the Roster."
        Case "Leave"
            NoteFor = "LEAVE (input)" & vbLf & "One row per leave period (From date to" & vbLf & "To date). Shift All blocks the whole date;" & vbLf & "Day, Evening or Night blocks that shift" & vbLf & "and its standby."
        Case "Roster"
            NoteFor = "ROSTER (output)" & vbLf & "One row per date with the person in each slot." & vbLf & "GAP (pink): could not be filled without" & vbLf & "breaking a rule; see the Review sheet." & vbLf & "Yellow: an exception you approved." & vbLf & "Generate roster overwrites this sheet."
        Case "Review"
            NoteFor = "REVIEW (output)" & vbLf & "One row per GAP: the rule not met, why," & vbLf & "and who could be approved. Type a staff name" & vbLf & "in Approve and click Apply approvals." & vbLf & "Long message lists appear from column I."
        Case "Summary"
            NoteFor = "SUMMARY (output)" & vbLf & "Per person: active slots, eligible dates," & vbLf & "ratio (active / eligible) and standby slots." & vbLf & "Spread = highest ratio minus lowest."
        Case "Approvals"
            NoteFor = "APPROVALS (hidden, kept by the macros)" & vbLf & "The exceptions you approved and the rules" & vbLf & "each one breaks. Do not edit."
        Case "Test"
            NoteFor = "TEST (hidden)" & vbLf & "Scenarios and expected results used by" & vbLf & "Run self-test. Do not edit."
        Case Else
            NoteFor = ""
    End Select
End Function

' Saves the workbook as dist\PHRosterPlanner.xlsm under the repository folder; returns the path.
Private Function SaveBuilt(ByVal wb As Workbook, ByVal repo As String) As String
    Dim distFolder As String
    Dim outPath As String

    distFolder = repo & "\dist"
    If Not FolderExists(distFolder) Then
        MkDir distFolder
    End If
    outPath = distFolder & "\" & OUT_NAME
    If FileExists(outPath) Then
        Kill outPath
    End If
    wb.SaveAs outPath, xlOpenXMLWorkbookMacroEnabled
    SaveBuilt = outPath
End Function
