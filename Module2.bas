Attribute VB_Name = "Module2"
Option Explicit

Type SheetConfig
    sheetName As String
    cwStart As Integer
    cwEnd As Integer
End Type

Sub ExportReport_Advanced_PromptSection()
    Dim sectionInput As String, stageInput As String
    
    sectionInput = InputBox("Nh?p S? Section (e.g: 1140):", "Ch?n Section")
    If sectionInput = "" Then Exit Sub
    
    ' H?i Stage of Exam
    stageInput = InputBox("Nh?p Stage of Exam:" & vbCrLf & vbCrLf & _
                         "New = New examination" & vbCrLf & _
                         "R1 = 1st Repair" & vbCrLf & _
                         "R2 = 2nd Repair" & vbCrLf & _
                         "PWHT = Post Weld Heat Treatment", "Ch?n Stage", "New")
    If stageInput = "" Then stageInput = "New"
    
    Call ExportReport_Advanced_WithSectionNumber(sectionInput, stageInput)
End Sub

Sub ExportReport_Advanced_WithSectionNumber(sectionInput As String, stageInput As String)
    Dim wsCtrl As Worksheet, wbNew As Object
    Dim sheetConfigs() As SheetConfig, defectCWs As Collection
    Dim WeldDrawingNo As String, sectionType As String
    Dim fullSectionID As String
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    
    On Error GoTo Cleanup
    
    Set wsCtrl = ThisWorkbook.Sheets("Control")
    WeldDrawingNo = "01430-E0005801110-R01"
    fullSectionID = "N" & sectionInput & "-25"
    
    Debug.Print String(50, "=")
    Debug.Print "=== EXPORT REPORT FOR SECTION " & sectionInput & " + STAGE " & stageInput & " ==="
    Debug.Print "Full Section ID: " & fullSectionID
    
    sectionType = DetermineSectionType(sectionInput)
    If sectionType = "" Then GoTo Cleanup
    Debug.Print "Auto-detected section type: " & sectionType
    
    sheetConfigs = LoadSheetConfigs(sectionType)
    
    Debug.Print "Calling FindDefectiveCWs..."
    Set defectCWs = FindDefectiveCWsFiltered(wsCtrl, sectionInput, stageInput)
    Debug.Print "FindDefectiveCWs completed with " & defectCWs.count & " defective CWs"
    
    Set wbNew = CreateOptimizedWorkbook(sheetConfigs, defectCWs)
    
    Dim ws As Object
    For Each ws In wbNew.Sheets
        Call SetupSheetHeadersCompleteFixed(ws, wsCtrl, WeldDrawingNo, sectionType, fullSectionID, sectionInput, stageInput)
        Call PopulateSheetDataFixedByUserInput(wsCtrl, ws, sheetConfigs, defectCWs, WeldDrawingNo, sectionInput, stageInput)
    Next ws
    
    Call SortSheetsByCWNumber(wbNew)
    Call DeleteEmptySheets(wbNew)
    Call ColorizeSheetTabs(wbNew)
    
    ' ===== THÊM ÐO?N NÀY: XÓA SHEETS KHÔNG CÓ REPAIR =====
    If Left(UCase(Trim(stageInput)), 1) = "R" Then
        Call DeleteNonRepairSheets(wbNew, wsCtrl, sectionInput, stageInput)
    End If
    ' ===== H?T ÐO?N THÊM =====
    Call RenumberRepairSheets(wbNew, stageInput)
    Call UpdatePageNumbers(wbNew, sectionType, defectCWs)
Cleanup:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    
    If Err.Number <> 0 Then
        MsgBox "Error in export: " & Err.Description, vbExclamation
    Else
        MsgBox "Hoàn thành báo cáo Section: " & sectionInput & " (" & sectionType & ") - Stage: " & stageInput, vbInformation
    End If
End Sub

Private Function GetFilteredRowsBySectionInput(wsCtrl As Worksheet, sectionInput As String, stageInput As String) As Collection
    Dim results As New Collection
    Dim lastRow As Long, r As Long
    Dim fullSectionID As String
    Dim currentStage As String
    
    fullSectionID = "N" & sectionInput & "-25"
    lastRow = wsCtrl.Cells(wsCtrl.Rows.count, "B").End(xlUp).Row
    
    Debug.Print "=== FILTERING ROWS FOR REPAIR ==="
    Debug.Print "Section: " & fullSectionID & ", Stage: " & stageInput
    
    For r = 5 To lastRow
        ' Check section match
        If InStr(UCase(wsCtrl.Cells(r, "B").Value), UCase(fullSectionID)) > 0 Then
            currentStage = UCase(Trim(wsCtrl.Cells(r, "D").Value))
            
            ' CH? L?Y CÁC ROW CÓ STAGE = STAGEINPUT
            If currentStage = UCase(stageInput) Then
                results.Add r
                Debug.Print "Row " & r & ": " & wsCtrl.Cells(r, "F").Value & " - Stage: " & currentStage
            End If
        End If
    Next r
    
    Debug.Print "Total filtered rows: " & results.count
    Set GetFilteredRowsBySectionInput = results
End Function


Private Function FindDefectiveCWsFiltered(wsCtrl As Worksheet, sectionInput As String, stageInput As String) As Collection
    Dim defectCWs As New Collection
    Dim rowsToProcess As Collection
    Dim idx As Long, r As Long
    Dim cwNumber As Integer
    Dim defectCount As Long
    
    Debug.Print "=== FINDING DEFECTIVE CWs (FILTERED BY SECTION + STAGE) ==="
    
    Set rowsToProcess = GetFilteredRowsBySectionInput(wsCtrl, sectionInput, stageInput)
    
    For idx = 1 To rowsToProcess.count
        r = rowsToProcess(idx)
        
        defectCount = 0
        If IsNumeric(wsCtrl.Cells(r, "L").Value) Then
            defectCount = CLng(wsCtrl.Cells(r, "L").Value)
        End If
        
        cwNumber = ExtractCWNumber(wsCtrl.Cells(r, "F").Value)
        
        Debug.Print "Row " & r & ": " & wsCtrl.Cells(r, "F").Value & " | Column L: " & wsCtrl.Cells(r, "L").Value & " | Defect Count: " & defectCount
        
        If defectCount > 0 And cwNumber > 0 Then
            On Error Resume Next
            defectCWs.Add cwNumber, CStr(cwNumber)
            If Err.Number = 0 Then
                Debug.Print "? DEFECTIVE CW: " & wsCtrl.Cells(r, "F").Value & " (" & defectCount & " defects)"
            End If
            On Error GoTo 0
        ElseIf cwNumber > 0 Then
            Debug.Print "? ACC CW: " & wsCtrl.Cells(r, "F").Value & " (0 defects)"
        End If
    Next idx
    
    Debug.Print "Total defective CWs: " & defectCWs.count
    Set FindDefectiveCWsFiltered = defectCWs
End Function

Private Sub PopulateSheetDataFixedByUserInput(wsCtrl As Worksheet, wsTarget As Object, sheetConfigs() As SheetConfig, defectCWs As Collection, WeldDrawingNo As String, userInput As String, stageInput As String)
    Dim rowsToProcess As Collection
    Dim idx As Long, rowNum As Long
    Dim outRow As Long
    Dim cwNumber As Integer
    Dim stage As String
    Dim isDefective As Boolean
    Dim dataWritten As Boolean
    
    Set rowsToProcess = GetFilteredRowsBySectionInput(wsCtrl, userInput, stageInput)
    
    If rowsToProcess.count > 0 Then
        stage = wsCtrl.Cells(rowsToProcess(1), "D").Value
    Else
        stage = stageInput
    End If
    
    outRow = 22
    dataWritten = False
    
    Debug.Print "=== POPULATING SHEET: " & wsTarget.Name & " ==="
    
    If rowsToProcess.count = 0 Then
        MsgBox "Không tìm th?y d? li?u cho Section: N" & userInput & "-25 + Stage: " & stageInput, vbExclamation
        Exit Sub
    End If
    
    For idx = 1 To rowsToProcess.count
        rowNum = rowsToProcess(idx)
        cwNumber = ExtractCWNumber(wsCtrl.Cells(rowNum, "F").Value)
        isDefective = IsInCollection(defectCWs, cwNumber)
        
        Debug.Print "Processing CW" & cwNumber & " (Row " & rowNum & ") - Defective: " & isDefective & " - Sheet: " & wsTarget.Name
        
        If ShouldIncludeInSheetFixed(wsTarget.Name, cwNumber, sheetConfigs, defectCWs) Then
            Call WriteDataRowFixed(wsTarget, wsCtrl, rowNum, outRow, cwNumber, WeldDrawingNo, stage)
            Debug.Print "  ? Written to row " & outRow & " with No " & cwNumber
            dataWritten = True
        Else
            Debug.Print "  ? Skipped (doesn't belong to this sheet)"
        End If
    Next idx
    
    If dataWritten Then
        With wsTarget.Range(wsTarget.Cells(outRow, "B"), wsTarget.Cells(outRow, "AP"))
            .Merge
            .Value = "BLANK"
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Font.Name = "Times New Roman"
            .Font.Size = 10
        End With
        Debug.Print "Added BLANK row at " & outRow
    Else
        Debug.Print "No data written, skipping BLANK row"
    End If
End Sub

Private Function LoadSheetConfigs(sectionType As String) As SheetConfig()
    Dim configs() As SheetConfig
    
    Select Case UCase(sectionType)
        Case "BOT", "BOTTOM"
            ReDim configs(1 To 6)
            configs(1) = CreateSheetConfig("CW1", 1, 1)
            configs(2) = CreateSheetConfig("CW2", 2, 2)
            configs(3) = CreateSheetConfig("CW3", 3, 3)
            configs(4) = CreateSheetConfig("CW4", 4, 4)
            configs(5) = CreateSheetConfig("CW5", 5, 5)
            configs(6) = CreateSheetConfig("CW6", 6, 6)
            
        Case "MID1", "MID 1", "MIDDLE 1"
            ReDim configs(1 To 5)
            configs(1) = CreateSheetConfig("CW1", 1, 1)
            configs(2) = CreateSheetConfig("CW2", 2, 2)
            configs(3) = CreateSheetConfig("CW3-4", 3, 4)
            configs(4) = CreateSheetConfig("CW5-6", 5, 6)
            configs(5) = CreateSheetConfig("CW7", 7, 7)
            
        Case "MID2", "MID 2", "MIDDLE 2"
            ReDim configs(1 To 4)
            configs(1) = CreateSheetConfig("CW1", 1, 1)
            configs(2) = CreateSheetConfig("CW2", 2, 2)
            configs(3) = CreateSheetConfig("CW3-6", 3, 6)
            configs(4) = CreateSheetConfig("CW7", 7, 7)
            
        Case "TOP"
            ReDim configs(1 To 7)
            configs(1) = CreateSheetConfig("CW1", 1, 1)
            configs(2) = CreateSheetConfig("CW2-3", 2, 3)
            configs(3) = CreateSheetConfig("CW4-7", 4, 7)
            configs(4) = CreateSheetConfig("CW8-10", 8, 10)
            configs(5) = CreateSheetConfig("CW11", 11, 11)
            configs(6) = CreateSheetConfig("CW12-13", 12, 13)
            configs(7) = CreateSheetConfig("CW14", 14, 14)
        Case Else
            MsgBox "Unknown section type: " & sectionType, vbExclamation
            ReDim configs(1 To 1)
    End Select
    
    LoadSheetConfigs = configs
End Function

Private Function CreateSheetConfig(sheetName As String, cwStart As Integer, cwEnd As Integer) As SheetConfig
    Dim config As SheetConfig
    config.sheetName = sheetName
    config.cwStart = cwStart
    config.cwEnd = cwEnd
    CreateSheetConfig = config
End Function

Private Function ExtractCWNumber(cwString As String) As Integer
    Dim i As Integer
    Dim numStr As String
    Dim currentChar As String
    
    For i = 1 To Len(cwString)
        currentChar = Mid(cwString, i, 1)
        
        If IsNumeric(currentChar) Then
            numStr = numStr & currentChar
        ElseIf currentChar = "-" And numStr <> "" Then
            ' ? D?NG KHI G?P D?U G?CH NGANG SAU KHI ÐÃ CÓ S?
            Exit For
        ElseIf numStr <> "" And Not IsNumeric(currentChar) And currentChar <> "-" Then
            ' D?ng khi g?p ký t? không ph?i s? (tr? d?u -)
            Exit For
        End If
    Next i
    
    If Len(numStr) > 0 Then
        ExtractCWNumber = CInt(numStr)
    Else
        ExtractCWNumber = 0
    End If
End Function

Private Function CreateOptimizedWorkbook(sheetConfigs() As SheetConfig, defectCWs As Collection) As Object
    Dim wbNew As Object
    Dim ws As Object
    Dim i As Integer, j As Integer
    Dim finalSheetName As String
    Dim remainingCWs As Collection
    Dim firstSheetCreated As Boolean
    
    Debug.Print "=== CREATING SHEETS ==="
    
    ThisWorkbook.Sheets("Form_Std").Copy
    Set wbNew = ActiveSheet.Parent
    Set ws = wbNew.ActiveSheet
    firstSheetCreated = False
    
    For i = 1 To UBound(sheetConfigs)
        Set remainingCWs = GetRemainingCWs(sheetConfigs(i), defectCWs)
        finalSheetName = CalculateFinalSheetName(sheetConfigs(i), remainingCWs)
        
        If remainingCWs.count > 0 And finalSheetName <> "" Then
            If Not firstSheetCreated Then
                ws.Name = finalSheetName
                firstSheetCreated = True
                Debug.Print "Used first sheet for: " & finalSheetName
            Else
                ThisWorkbook.Sheets("Form_Std").Copy After:=wbNew.Sheets(wbNew.Sheets.count)
                Set ws = wbNew.ActiveSheet
                ws.Name = finalSheetName
                Debug.Print "Created normal sheet: " & finalSheetName
            End If
        End If
    Next i
    
    If Not firstSheetCreated Then
        Application.DisplayAlerts = False
        wbNew.Sheets(1).Delete
        Application.DisplayAlerts = True
    End If
    
    Debug.Print "Creating defect sheets..."
    For i = 1 To UBound(sheetConfigs)
        For j = sheetConfigs(i).cwStart To sheetConfigs(i).cwEnd
            If IsInCollection(defectCWs, j) Then
                ThisWorkbook.Sheets("Form_Std").Copy After:=wbNew.Sheets(wbNew.Sheets.count)
                Set ws = wbNew.ActiveSheet
                ws.Name = "CW" & j & "_Defect"
                Debug.Print "Created defect sheet: CW" & j & "_Defect"
            End If
        Next j
    Next i
    
    Set CreateOptimizedWorkbook = wbNew
End Function



Private Function GetRemainingCWs(config As SheetConfig, defectCWs As Collection) As Collection
    Dim remainingCWs As New Collection
    Dim i As Integer
    
    Debug.Print "  GetRemainingCWs for " & config.sheetName & " (range " & config.cwStart & "-" & config.cwEnd & "):"
    
    For i = config.cwStart To config.cwEnd
        If Not IsInCollection(defectCWs, i) Then
            remainingCWs.Add i
            Debug.Print "    ? CW" & i & " is ACC (remaining)"
        Else
            Debug.Print "    ? CW" & i & " is REJ (has defects)"
        End If
    Next i
    
    Debug.Print "  Total remaining CWs: " & remainingCWs.count
    Set GetRemainingCWs = remainingCWs
End Function

Private Function CalculateFinalSheetName(config As SheetConfig, remainingCWs As Collection) As String
    Debug.Print "  CalculateFinalSheetName for " & config.sheetName & " with " & remainingCWs.count & " remaining CWs"
    
    If remainingCWs.count = 0 Then
        CalculateFinalSheetName = ""
        Debug.Print "    ? No remaining CWs, no sheet needed"
    ElseIf remainingCWs.count = 1 Then
        CalculateFinalSheetName = "CW" & remainingCWs(1)
        Debug.Print "    ? Single CW: " & CalculateFinalSheetName
    ElseIf config.cwStart = config.cwEnd Then
        CalculateFinalSheetName = config.sheetName
        Debug.Print "    ? Single CW config: " & CalculateFinalSheetName
    Else
        Dim minCW As Integer, maxCW As Integer
        minCW = remainingCWs(1)
        maxCW = remainingCWs(remainingCWs.count)
        
        Dim i As Integer
        For i = 1 To remainingCWs.count
            If remainingCWs(i) < minCW Then minCW = remainingCWs(i)
            If remainingCWs(i) > maxCW Then maxCW = remainingCWs(i)
        Next i
        
        If minCW = maxCW Then
            CalculateFinalSheetName = "CW" & minCW
        Else
            CalculateFinalSheetName = "CW" & minCW & "-" & maxCW
        End If
        Debug.Print "    ? Range: " & CalculateFinalSheetName
    End If
End Function

Private Sub SetupSheetHeadersCompleteFixed(ws As Object, wsCtrl As Worksheet, WeldDrawingNo As String, sectionType As String, sectionID As String, sectionInput As String, stageInput As String)
    Dim rowsToProcess As Collection
    Dim inspectionDate As String, examDate As String
    
    Set rowsToProcess = GetFilteredRowsBySectionInput(wsCtrl, sectionInput, stageInput)
    
    If rowsToProcess.count > 0 Then
        inspectionDate = wsCtrl.Cells(rowsToProcess(1), "N").Value
        examDate = wsCtrl.Cells(rowsToProcess(1), "E").Value
    Else
        inspectionDate = ""
        examDate = ""
    End If
    
    Debug.Print "=== SETTING UP HEADERS FOR SHEET: " & ws.Name & " ==="
    Debug.Print "Section ID: " & sectionID
    Debug.Print "Inspection Date: " & inspectionDate
    Debug.Print "Exam Date: " & examDate
    Debug.Print "Drawing No: " & WeldDrawingNo
    Debug.Print "Section Type: " & sectionType
    
    ws.Range("F8").Value = sectionID
    ws.Range("AM7").Value = inspectionDate
    ws.Range("AM8").Value = examDate
    ws.Range("C22").Value = WeldDrawingNo
    
    ' THÊM M?I: SET EXAMINATION STAGE
    Call SetExaminationStage(ws, stageInput)
    Call PopulateNamedParametersFixed(ws, sectionType, ws.Name)
End Sub

Private Sub PopulateNamedParametersFixed(ws As Object, sectionType As String, sheetName As String)
    Dim namedRangeName As String
    Dim sourceRange As Range
    Dim targetRange As Range
    
    namedRangeName = BuildNamedRangeNameFixed(sectionType, sheetName)
    
    Debug.Print "Sheet: " & sheetName & " -> Named Range: " & namedRangeName
    
    If namedRangeName = "" Then
        Debug.Print "Không có named range cho sheet: " & sheetName
        Exit Sub
    End If
    
    On Error Resume Next
    Set sourceRange = ThisWorkbook.Names(namedRangeName).RefersToRange
    On Error GoTo 0
    
    If Not sourceRange Is Nothing Then
        Set targetRange = ws.Range("G12:Z18")
        targetRange.Resize(sourceRange.Rows.count, sourceRange.Columns.count).Value = sourceRange.Value
        Debug.Print "Ðã di?n d? li?u t? " & namedRangeName & " vào sheet " & sheetName
    Else
        Debug.Print "Không tìm th?y named range: " & namedRangeName
    End If
End Sub

Private Function BuildNamedRangeNameFixed(sectionType As String, sheetName As String) As String
    Dim cwPart As String
    Dim cwNumber As Integer
    
    ' Xóa các suffix không c?n thi?t
    cwPart = Replace(sheetName, "_Defect", "")
    cwPart = Replace(cwPart, "_Normal", "")
    
    Debug.Print "SectionType: " & sectionType & ", SheetName: " & sheetName & ", CWPart: " & cwPart
    
    ' ? THÊM: LOGIC REVERSE MAPPING CHO SINGLE CW
    If UCase(sectionType) = "TOP" And Left(UCase(cwPart), 2) = "CW" Then
        cwNumber = ExtractCWNumber(cwPart)
        
        ' Map single CW to correct range
        Select Case cwNumber
            Case 2, 3
                cwPart = "CW2-3"
            Case 4, 5, 6, 7
                cwPart = "CW4-7"
            Case 8, 9, 10
                cwPart = "CW8-10"
            Case 12, 13
                cwPart = "CW12-13"
        End Select
        
        Debug.Print "TOP single CW" & cwNumber & " mapped to: " & cwPart
    End If
    
    ' ? THÊM: LOGIC CHO CÁC SECTION KHÁC
    If UCase(sectionType) = "MID1" And Left(UCase(cwPart), 2) = "CW" Then
        cwNumber = ExtractCWNumber(cwPart)
        Select Case cwNumber
            Case 3, 4
                cwPart = "CW3-4"
            Case 5, 6
                cwPart = "CW5-6"
        End Select
        Debug.Print "MID1 single CW" & cwNumber & " mapped to: " & cwPart
    End If
    
    If UCase(sectionType) = "MID2" And Left(UCase(cwPart), 2) = "CW" Then
        cwNumber = ExtractCWNumber(cwPart)
        Select Case cwNumber
            Case 3, 4, 5, 6
                cwPart = "CW3-6"
        End Select
        Debug.Print "MID2 single CW" & cwNumber & " mapped to: " & cwPart
    End If
    
    ' Existing mapping logic
    Select Case UCase(sectionType) & "_" & UCase(cwPart)
        ' BOT cases
        Case "BOT_CW1", "BOTTOM_CW1"
            BuildNamedRangeNameFixed = "BOT_CW1"
        Case "BOT_CW2", "BOTTOM_CW2"
            BuildNamedRangeNameFixed = "BOT_CW2"
        Case "BOT_CW3", "BOTTOM_CW3"
            BuildNamedRangeNameFixed = "BOT_CW3"
        Case "BOT_CW4", "BOTTOM_CW4"
            BuildNamedRangeNameFixed = "BOT_CW4"
        Case "BOT_CW5", "BOTTOM_CW5"
            BuildNamedRangeNameFixed = "BOT_CW5"
        Case "BOT_CW6", "BOTTOM_CW6"
            BuildNamedRangeNameFixed = "BOT_CW6"
            
        ' MID1 cases
        Case "MID1_CW1", "MID 1_CW1", "MIDDLE 1_CW1"
            BuildNamedRangeNameFixed = "MID1_CW1"
        Case "MID1_CW2", "MID 1_CW2", "MIDDLE 1_CW2"
            BuildNamedRangeNameFixed = "MID1_CW2"
        Case "MID1_CW3-4", "MID 1_CW3-4", "MIDDLE 1_CW3-4"
            BuildNamedRangeNameFixed = "MID1_CW34"
        Case "MID1_CW5-6", "MID 1_CW5-6", "MIDDLE 1_CW5-6"
            BuildNamedRangeNameFixed = "MID1_CW56"
        Case "MID1_CW7", "MID 1_CW7", "MIDDLE 1_CW7"
            BuildNamedRangeNameFixed = "MID1_CW7"
            
        ' MID2 cases
        Case "MID2_CW1", "MID 2_CW1", "MIDDLE 2_CW1"
            BuildNamedRangeNameFixed = "MID2_CW1"
        Case "MID2_CW2", "MID 2_CW2", "MIDDLE 2_CW2"
            BuildNamedRangeNameFixed = "MID2_CW2"
        Case "MID2_CW3-6", "MID 2_CW3-6", "MIDDLE 2_CW3-6"
            BuildNamedRangeNameFixed = "MID2_CW36"
        Case "MID2_CW7", "MID 2_CW7", "MIDDLE 2_CW7"
            BuildNamedRangeNameFixed = "MID2_CW7"
            
        ' TOP cases
        Case "TOP_CW1"
            BuildNamedRangeNameFixed = "TOP_CW1"
        Case "TOP_CW2-3"
            BuildNamedRangeNameFixed = "TOP_CW23"
        Case "TOP_CW4-7"
            BuildNamedRangeNameFixed = "TOP_CW47"
        Case "TOP_CW8-10"
            BuildNamedRangeNameFixed = "TOP_CW810"
        Case "TOP_CW11"
            BuildNamedRangeNameFixed = "TOP_CW11"
        Case "TOP_CW12-13"
            BuildNamedRangeNameFixed = "TOP_CW1213"
        Case "TOP_CW14"
            BuildNamedRangeNameFixed = "TOP_CW14"
            
        Case Else
            Debug.Print "Không tìm th?y named range cho: " & UCase(sectionType) & "_" & UCase(cwPart)
            BuildNamedRangeNameFixed = ""
    End Select
    
    Debug.Print "K?t qu? named range: " & BuildNamedRangeNameFixed
End Function


Private Function ShouldIncludeInSheetFixed(sheetName As String, cwNumber As Integer, sheetConfigs() As SheetConfig, defectCWs As Collection) As Boolean
    Dim isDefective As Boolean
    Dim i As Integer
    
    isDefective = IsInCollection(defectCWs, cwNumber)
    Debug.Print "    ShouldInclude? Sheet=" & sheetName & ", CW=" & cwNumber & ", Defective=" & isDefective
    
    If InStr(sheetName, "_Defect") > 0 Then
        Dim targetCW As Integer
        If InStr(sheetName, "CW") > 0 Then
            targetCW = ExtractCWNumber(sheetName)
            ShouldIncludeInSheetFixed = (isDefective And cwNumber = targetCW)
            Debug.Print "    ? Defect sheet logic: " & ShouldIncludeInSheetFixed & " (target=" & targetCW & ")"
            Exit Function
        End If
    End If
    
    For i = 1 To UBound(sheetConfigs)
        If IsSheetNameMatch(sheetName, sheetConfigs(i), defectCWs) Then
            ShouldIncludeInSheetFixed = (Not isDefective) And (cwNumber >= sheetConfigs(i).cwStart And cwNumber <= sheetConfigs(i).cwEnd)
            Debug.Print "    ? Normal sheet logic: " & ShouldIncludeInSheetFixed & " (range=" & sheetConfigs(i).cwStart & "-" & sheetConfigs(i).cwEnd & ")"
            Exit Function
        End If
    Next i
    
    ShouldIncludeInSheetFixed = False
    Debug.Print "    ? No match found: False"
End Function

Private Function IsSheetNameMatch(sheetName As String, config As SheetConfig, defectCWs As Collection) As Boolean
    If sheetName = config.sheetName Then
        IsSheetNameMatch = True
        Exit Function
    End If
    
    Dim remainingCWs As Collection
    Set remainingCWs = GetRemainingCWs(config, defectCWs)
    
    If remainingCWs.count > 0 Then
        Dim expectedName As String
        expectedName = CalculateFinalSheetName(config, remainingCWs)
        IsSheetNameMatch = (sheetName = expectedName)
    Else
        IsSheetNameMatch = False
    End If
End Function

Private Sub DeleteEmptySheets(wbNew As Object)
    Dim ws As Object
    Dim i As Integer
    
    Application.DisplayAlerts = False
    
    For i = wbNew.Sheets.count To 1 Step -1
        Set ws = wbNew.Sheets(i)
        
        If Application.WorksheetFunction.CountA(ws.Range("22:" & ws.Rows.count)) = 0 Then
            If wbNew.Sheets.count > 1 Then
                ws.Delete
            End If
        End If
    Next i
    
    Application.DisplayAlerts = True
End Sub

Private Sub ColorizeSheetTabs(wbNew As Object)
    Dim ws As Object
    Dim i As Integer
    Dim hasDefect As Boolean
    
    For i = 1 To wbNew.Sheets.count
        Set ws = wbNew.Sheets(i)
        
        hasDefect = CheckIfSheetHasDefect(ws)
        
        If hasDefect Then
            ws.Tab.Color = RGB(255, 50, 50)
        Else
            ws.Tab.Color = RGB(50, 200, 50)
        End If
    Next i
End Sub

Private Function CheckIfSheetHasDefect(ws As Object) As Boolean
    Dim lastRow As Long, r As Long
    
    If InStr(UCase(ws.Name), "_DEFECT") > 0 Then
        CheckIfSheetHasDefect = True
        Exit Function
    End If
    
    On Error Resume Next
    lastRow = ws.Cells(ws.Rows.count, "AO").End(xlUp).Row
    On Error GoTo 0
    
    If lastRow < 22 Then lastRow = 30
    
    For r = 22 To lastRow
        If ws.Cells(r, "AO").Value = "REJ" Then
            CheckIfSheetHasDefect = True
            Exit Function
        End If
    Next r
    
    CheckIfSheetHasDefect = False
End Function

Private Function IsInCollection(col As Collection, Value As Integer) As Boolean
    On Error Resume Next
    Dim temp As Variant
    temp = col(CStr(Value))
    IsInCollection = (Err.Number = 0)
    On Error GoTo 0
End Function

Private Sub WriteDataRowFixed(ws As Object, wsCtrl As Worksheet, r As Long, ByRef outRow As Long, ByVal cwNo As Integer, WeldDrawingNo As String, stage As String)
    Dim weldProcess As String
    Dim currentDefects As Collection
    Dim originalDefects As Collection
    Dim defect As Variant
    Dim firstRow As Long, lastRow As Long
    Dim i As Integer
    Dim currentWeld As String
    Dim totalDefects As Integer
    
    Select Case UCase(stage)
        Case "NEW", "PWHT"
            weldProcess = "SAW"
        Case Else
            weldProcess = "FCAW"
    End Select
    
    currentWeld = wsCtrl.Cells(r, "F").Value
    
    If UCase(stage) <> "NEW" And UCase(stage) <> "PWHT" And Left(UCase(stage), 1) = "R" Then
        ' REPAIR STAGE
        ' 1. L?y original defects t? NEW d? bi?t t?ng s? defects ban d?u
        Set originalDefects = GetOriginalDefectsFromPreviousStage(wsCtrl, ExtractSectionNumber(wsCtrl.Cells(r, "B").Value), currentWeld, stage)
        totalDefects = originalDefects.count
        
        ' 2. L?y current defects t? repair row hi?n t?i
        Set currentDefects = CollectAndSortDefects(wsCtrl, r)
        
        Debug.Print "REPAIR STAGE: Total original defects: " & totalDefects & ", Current defects in repair: " & currentDefects.count
    Else
        ' NEW/PWHT STAGE
        Set originalDefects = CollectAndSortDefects(wsCtrl, r)
        totalDefects = originalDefects.count
        Debug.Print "NEW/PWHT STAGE: " & totalDefects & " defects"
    End If
    
    If totalDefects = 0 Then
        ' Không có defect nào
        Call WriteSingleWeldRow(ws, wsCtrl, r, outRow, cwNo, WeldDrawingNo, weldProcess, "ACC", Nothing, 0)
        outRow = outRow + 1
    Else
        firstRow = outRow
        
        ' GHI T?T C? DEFECTS THEO ID T? NEW
        For i = 1 To totalDefects
            If UCase(stage) <> "NEW" And UCase(stage) <> "PWHT" And Left(UCase(stage), 1) = "R" Then
                ' REPAIR: Tìm xem defect ID này có trong current repair không
                Set defect = FindDefectInRepairByID(currentDefects, i)
            Else
                ' NEW: L?y defect bình thu?ng
                Set defect = originalDefects(i)
            End If
            
            Call WriteSingleWeldRow(ws, wsCtrl, r, outRow, cwNo, WeldDrawingNo, weldProcess, "REJ", defect, i)
            outRow = outRow + 1
        Next i
        
        lastRow = outRow - 1
        
        ' MERGE CELLS
        Application.DisplayAlerts = False
        If UCase(stage) <> "NEW" And UCase(stage) <> "PWHT" And Left(UCase(stage), 1) = "R" Then
            ws.Range("B" & firstRow & ":B" & lastRow).Merge
            ws.Range("C" & firstRow & ":C" & lastRow).Merge
            ws.Range("O" & firstRow & ":O" & lastRow).Merge
            ws.Range("T" & firstRow & ":T" & lastRow).Merge
            ws.Range("AP" & firstRow & ":AP" & lastRow).Merge
        Else
            ws.Range("B" & firstRow & ":B" & lastRow).Merge
            ws.Range("C" & firstRow & ":C" & lastRow).Merge
            ws.Range("O" & firstRow & ":O" & lastRow).Merge
            ws.Range("T" & firstRow & ":T" & lastRow).Merge
            ws.Range("X" & firstRow & ":X" & lastRow).Merge
            ws.Range("Z" & firstRow & ":Z" & lastRow).Merge
            ws.Range("AD" & firstRow & ":AD" & lastRow).Merge
            ws.Range("AP" & firstRow & ":AP" & lastRow).Merge
        End If
        Application.DisplayAlerts = True
        
        ws.Range("B" & firstRow).VerticalAlignment = xlCenter
        ws.Range("C" & firstRow).VerticalAlignment = xlCenter
        ws.Range("O" & firstRow).VerticalAlignment = xlCenter
        ws.Range("T" & firstRow).VerticalAlignment = xlCenter
        ws.Range("AP" & firstRow).VerticalAlignment = xlCenter
        
        If UCase(stage) = "NEW" Or UCase(stage) = "PWHT" Then
            ws.Range("X" & firstRow).VerticalAlignment = xlCenter
            ws.Range("Z" & firstRow).VerticalAlignment = xlCenter
            ws.Range("AD" & firstRow).VerticalAlignment = xlCenter
        End If
    End If
End Sub

Private Sub WriteSingleWeldRow(ws As Object, wsCtrl As Worksheet, r As Long, rowPos As Long, cwNo As Integer, WeldDrawingNo As String, weldProcess As String, status As String, defect As Variant, defectSeq As Integer)
    If rowPos >= 37 Then Exit Sub
    
    Dim currentStage As String  ' ? CH? KHAI BÁO 1 L?N
    currentStage = UCase(Trim(wsCtrl.Cells(r, "D").Value))
    
    ' Ði?n thông tin co b?n
    If (InStr(ws.Name, "R1") > 0 Or InStr(ws.Name, "R2") > 0 Or InStr(ws.Name, "R3") > 0) Then
        ws.Cells(rowPos, "B").Value = ws.Index
    Else
        ws.Cells(rowPos, "B").Value = cwNo
    End If
    
    ws.Cells(rowPos, "C").Value = WeldDrawingNo
    ws.Cells(rowPos, "O").Value = wsCtrl.Cells(r, "F").Value
    ws.Cells(rowPos, "T").Value = wsCtrl.Cells(r, "G").Value
    
    ' WELD LENGTH VÀ TEST LENGTH
    If currentStage = "NEW" Or currentStage = "PWHT" Then
        ws.Cells(rowPos, "X").Value = wsCtrl.Cells(r, "H").Value
        ws.Cells(rowPos, "Z").Value = wsCtrl.Cells(r, "J").Value
    Else
        ws.Cells(rowPos, "X").Value = 300
        ws.Cells(rowPos, "Z").Value = 300
    End If
    
    ws.Cells(rowPos, "AD").Value = weldProcess
    
    If IsNumeric(wsCtrl.Cells(r, "I").Value) Then
        ws.Cells(rowPos, "AP").Value = Format(wsCtrl.Cells(r, "I").Value, "0") & "%"
    Else
        ws.Cells(rowPos, "AP").Value = wsCtrl.Cells(r, "I").Value
    End If
    
    ' XÓA DÒNG NÀY: Dim currentStage As String
    ' XÓA DÒNG NÀY: currentStage = UCase(Trim(wsCtrl.Cells(r, "D").Value))
    
    If IsEmpty(defect) Or defect Is Nothing Then
        ws.Range(ws.Cells(rowPos, "AH"), ws.Cells(rowPos, "AN")).Value = "-"
        ws.Cells(rowPos, "AO").Value = "ACC"
    Else
        If currentStage = "NEW" Or currentStage = "PWHT" Then
            ws.Cells(rowPos, "AH").Value = defectSeq
            ws.Cells(rowPos, "AI").Value = defect("Type")
            ws.Cells(rowPos, "AJ").Value = defect("Location")
            ws.Cells(rowPos, "AK").Value = defect("Length")
            ws.Cells(rowPos, "AL").Value = defect("Depth")
            ws.Cells(rowPos, "AM").Value = defect("Width")
            
            If IsNumeric(defect("Amp")) Then
                ws.Cells(rowPos, "AN").Value = Format(defect("Amp"), "0") & "%"
            Else
                ws.Cells(rowPos, "AN").Value = defect("Amp")
            End If
            
            ws.Cells(rowPos, "AO").Value = "REJ"
        Else
            Call WriteRepairDefectRow(ws, wsCtrl, r, rowPos, defect, defectSeq)
        End If
    End If
End Sub



Private Function CollectAndSortDefects(wsCtrl As Worksheet, r As Long) As Collection
    Dim defects As New Collection
    Dim defectIndex As Integer
    Dim startCol As Integer
    Dim defectData As Object
    
    On Error GoTo ErrorHandler
    
    For defectIndex = 1 To 20
        startCol = 16 + (defectIndex - 1) * 7
        
        ' ? THÊM BOUNDS CHECK
        If startCol + 6 > 16384 Then  ' Excel max columns
            Debug.Print "Column out of range: " & startCol + 6
            Exit For
        End If
        
        If Trim(wsCtrl.Cells(r, startCol).Value) <> "" And Trim(wsCtrl.Cells(r, startCol).Value) <> "-" Then
            Set defectData = CreateObject("Scripting.Dictionary")
            defectData("Type") = wsCtrl.Cells(r, startCol).Value
            defectData("Location") = wsCtrl.Cells(r, startCol + 1).Value
            defectData("Length") = wsCtrl.Cells(r, startCol + 2).Value
            defectData("Depth") = wsCtrl.Cells(r, startCol + 3).Value
            defectData("Width") = wsCtrl.Cells(r, startCol + 4).Value
            defectData("Amp") = wsCtrl.Cells(r, startCol + 5).Value
            defectData("Indications") = wsCtrl.Cells(r, startCol + 6).Value
            
            defects.Add defectData
            Debug.Print "Added defect " & defectIndex & " at column " & startCol
        End If
    Next defectIndex
    
    Debug.Print "Total defects found: " & defects.count
    
    If defects.count > 1 Then
        Call SortDefectsByLocation(defects)
    End If
    
    Set CollectAndSortDefects = defects
    Exit Function
    
ErrorHandler:
    Debug.Print "Error in CollectAndSortDefects: " & Err.Description
    Debug.Print "defectIndex: " & defectIndex & ", startCol: " & startCol
    Set CollectAndSortDefects = defects
End Function

Private Sub SortDefectsByLocation(defects As Collection)
    If defects.count <= 1 Then Exit Sub
    
    On Error GoTo ErrorHandler
    
    ' ? SAFE BUBBLE SORT IMPLEMENTATION
    Dim i As Long, j As Long
    Dim defectArray() As Object
    Dim temp As Object
    Dim swapped As Boolean
    
    ' Convert collection to array
    ReDim defectArray(1 To defects.count)
    For i = 1 To defects.count
        Set defectArray(i) = defects(i)
    Next i
    
    ' Sort array
    For i = 1 To UBound(defectArray) - 1
        swapped = False
        For j = 1 To UBound(defectArray) - i
            If Val(defectArray(j)("Location")) > Val(defectArray(j + 1)("Location")) Then
                Set temp = defectArray(j)
                Set defectArray(j) = defectArray(j + 1)
                Set defectArray(j + 1) = temp
                swapped = True
            End If
        Next j
        If Not swapped Then Exit For
    Next i
    
    ' Clear collection and rebuild
    For i = defects.count To 1 Step -1
        defects.Remove i
    Next i
    
    For i = 1 To UBound(defectArray)
        defects.Add defectArray(i)
    Next i
    
    Exit Sub
    
ErrorHandler:
    Debug.Print "Error in SortDefectsByLocation: " & Err.Description
    Debug.Print "defects.Count: " & defects.count
End Sub

Private Function DetermineSectionType(sectionInput As String) As String
    Dim wsMatrix As Worksheet
    Dim fullID As String
    Dim found As Range
    
    fullID = "N" & sectionInput & "-25"
    Set wsMatrix = ThisWorkbook.Sheets("Sec. ID Matrix")
    
    Set found = wsMatrix.Range("E4:H1000").Find(What:=fullID, LookAt:=xlWhole)
    
    If Not found Is Nothing Then
        DetermineSectionType = Trim(wsMatrix.Cells(3, found.Column).Value)
        Debug.Print "Section " & sectionInput & " (" & fullID & ") -> " & DetermineSectionType
    Else
        MsgBox "ERROR: Cannot find " & fullID & " in Sec. ID Matrix!", vbExclamation
        DetermineSectionType = ""
    End If
End Function

Private Sub SortSheetsByCWNumber(wbNew As Object)
    Dim sheetCount As Integer
    Dim i As Integer, j As Integer
    Dim sheet1 As Object, sheet2 As Object
    Dim cw1 As Integer, cw2 As Integer
    Dim swapped As Boolean
    
    sheetCount = wbNew.Sheets.count
    Debug.Print "=== SORTING " & sheetCount & " SHEETS BY CW NUMBER ==="
    
    For i = 1 To sheetCount - 1
        swapped = False
        For j = 1 To sheetCount - i
            Set sheet1 = wbNew.Sheets(j)
            Set sheet2 = wbNew.Sheets(j + 1)
            
            cw1 = ExtractCWNumberFromSheetName(sheet1.Name)
            cw2 = ExtractCWNumberFromSheetName(sheet2.Name)
            
            Debug.Print "Comparing: " & sheet1.Name & " (CW" & cw1 & ") vs " & sheet2.Name & " (CW" & cw2 & ")"
            
            If cw1 > cw2 Then
                sheet2.Move Before:=sheet1
                swapped = True
                Debug.Print "  ? Swapped: " & sheet2.Name & " moved before " & sheet1.Name
            End If
        Next j
        If Not swapped Then Exit For
    Next i
    
    Debug.Print "Sheet sorting completed!"
    
    For i = 1 To wbNew.Sheets.count
        Debug.Print "Final order " & i & ": " & wbNew.Sheets(i).Name
    Next i
End Sub

Private Function ExtractCWNumberFromSheetName(sheetName As String) As Integer
    Dim cwNum As Integer
    
    If InStr(sheetName, "CW") > 0 Then
        cwNum = ExtractCWNumber(sheetName)
    Else
        cwNum = 999
    End If
    
    If cwNum = 0 Then cwNum = 999
    
    ExtractCWNumberFromSheetName = cwNum
End Function
' ==============================
' PAGE NUMBERING MODULE
' ==============================

' Get total CWs for each section type
Private Function GetSectionCWCount(sectionType As String) As Integer
    Select Case UCase(Trim(sectionType))
        Case "BOT", "TBT (BOT)", "TBT"
            GetSectionCWCount = 6
        Case "MID 1", "MID1", "MIDDLE 1"
            GetSectionCWCount = 7
        Case "MID 2", "MID2", "MIDDLE 2"
            GetSectionCWCount = 7
        Case "TOP"
            GetSectionCWCount = 14
        Case Else
            GetSectionCWCount = 0
    End Select
End Function

' Calculate total image file pages
Private Function CalculateImagePages(sectionType As String, defectCWs As Collection) As Integer
    Dim totalCWs As Integer
    Dim defectCount As Integer
    
    totalCWs = GetSectionCWCount(sectionType)
    defectCount = defectCWs.count
    
    ' Image pages = Total CWs + Extra pages for defects
    CalculateImagePages = totalCWs + defectCount
    
    Debug.Print "Image pages calculation:"
    Debug.Print "  Section: " & sectionType & " (total CWs: " & totalCWs & ")"
    Debug.Print "  Defective CWs: " & defectCount
    Debug.Print "  Image pages: " & totalCWs & " + " & defectCount & " = " & CalculateImagePages
End Function

Private Sub UpdatePageNumbers(wbNew As Object, sectionType As String, defectCWs As Collection)
    Dim infoPages As Integer
    Dim imagePages As Integer
    Dim totalPages As Integer
    Dim ws As Object
    Dim pageNum As Integer
    
    ' S? TRANG INFORMATION = S? SHEETS
    infoPages = wbNew.Sheets.count
    
    ' S? TRANG IMAGE = TOTAL CWs + DEFECT CWs (LOGIC CU)
    imagePages = GetSectionCWCount(sectionType) + defectCWs.count
    
    ' T?NG TRANG
    totalPages = infoPages + imagePages
    
    Debug.Print "=== PAGE NUMBERING ===\"
    Debug.Print "Information pages: " & infoPages
    Debug.Print "Image pages: " & imagePages
    Debug.Print "Total pages: " & totalPages
    
    ' GÁN PAGE NUMBERS VÀO AQ7
    pageNum = 1
    For Each ws In wbNew.Sheets
        ws.Cells(7, "AQ").Value = pageNum & " of " & totalPages
        Debug.Print "Sheet '" & ws.Name & "': " & pageNum & " of " & totalPages
        pageNum = pageNum + 1
    Next ws
End Sub



' Detailed breakdown for verification
Private Sub ShowPageBreakdown(sectionType As String, defectCWs As Collection, informationPages As Integer)
    Dim totalCWs As Integer
    Dim msg As String
    
    totalCWs = GetSectionCWCount(sectionType)
    
    msg = "PAGE BREAKDOWN VERIFICATION:" & vbCrLf & vbCrLf
    msg = msg & "SECTION: " & sectionType & vbCrLf
    msg = msg & "Total CWs in section: " & totalCWs & vbCrLf
    msg = msg & "Defective CWs: " & defectCWs.count & vbCrLf & vbCrLf
    
    msg = msg & "IMAGE FILE PAGES:" & vbCrLf
    msg = msg & "- Normal CW pages: " & totalCWs & vbCrLf
    msg = msg & "- Extra defect pages: " & defectCWs.count & vbCrLf
    msg = msg & "- Image subtotal: " & (totalCWs + defectCWs.count) & vbCrLf & vbCrLf
    
    msg = msg & "INFORMATION FILE PAGES:" & vbCrLf
    msg = msg & "- Exported sheets: " & informationPages & vbCrLf & vbCrLf
    
    msg = msg & "TOTAL: " & (informationPages + totalCWs + defectCWs.count) & " pages"
    
    Debug.Print msg
End Sub

Private Function GetOriginalDefectsFromPreviousStage(wsCtrl As Worksheet, sectionInput As String, currentWeld As String, currentStage As String) As Collection
    Dim originalDefects As New Collection
    Dim lastRow As Long, r As Long
    Dim fullSectionID As String
    Dim defects As Collection
    Dim baseWeld As String
    Dim targetStage As String
    
    fullSectionID = "N" & sectionInput & "-25"
    lastRow = wsCtrl.Cells(wsCtrl.Rows.count, "B").End(xlUp).Row
    
    ' Tách base weld name
    baseWeld = Replace(Replace(Replace(currentWeld, "R1", ""), "R2", ""), "R3", "")
    
    ' Xác d?nh stage c?n tìm
    If UCase(currentStage) = "R1" Then
        targetStage = "NEW"
    ElseIf UCase(currentStage) = "R2" Then
        targetStage = "R1"
    ElseIf UCase(currentStage) = "R3" Then
        targetStage = "R2"
    Else
        targetStage = "NEW"
    End If
    
    Debug.Print "=== LOOKING FOR DEFECTS FROM " & targetStage & " ==="
    Debug.Print "Section: " & fullSectionID & ", Weld: " & currentWeld & " -> Base: " & baseWeld
    
    For r = 5 To lastRow
        If InStr(UCase(wsCtrl.Cells(r, "B").Value), UCase(fullSectionID)) > 0 And _
           UCase(Trim(wsCtrl.Cells(r, "D").Value)) = UCase(targetStage) And _
           UCase(Trim(wsCtrl.Cells(r, "F").Value)) = UCase(Trim(baseWeld)) Then
            
            Set defects = CollectAndSortDefects(wsCtrl, r)
            
            Dim i As Integer
            For i = 1 To defects.count
                originalDefects.Add defects(i)
                Debug.Print "Found original defect " & i & ": " & defects(i)("Type")
            Next i
            
            Debug.Print "Total original defects from " & targetStage & ": " & originalDefects.count
            Set GetOriginalDefectsFromPreviousStage = originalDefects
            Exit Function
        End If
    Next r
    
    Debug.Print "WARNING: No " & targetStage & " record found for " & baseWeld
    Set GetOriginalDefectsFromPreviousStage = originalDefects
End Function


Private Function ExtractSectionNumber(fullID As String) As String
    Dim temp As String
    temp = Replace(fullID, "N", "")
    temp = Replace(temp, "-25", "")
    ExtractSectionNumber = temp
End Function

Private Sub WriteRepairDefectRow(ws As Object, wsCtrl As Worksheet, r As Long, rowPos As Long, defect As Variant, defectSeq As Integer)
    Dim repairResult As String
    Dim currentStage As String
    
    currentStage = UCase(Trim(wsCtrl.Cells(r, "D").Value))
    repairResult = UCase(Trim(wsCtrl.Cells(r, 13).Value))
    
    ' LUÔN GHI ID
    ws.Cells(rowPos, "AH").Value = defectSeq
    
    ' ===== LOGIC CU: R2+ AUTO ACC =====
    If Left(currentStage, 1) = "R" And Len(currentStage) > 1 Then
        Dim stageNumber As Integer
        stageNumber = Val(Mid(currentStage, 2, 1))
        
        If stageNumber > 1 Then
            ' R2, R3, R4... AUTO ACC
            ws.Cells(rowPos, "AI").Value = "-"
            ws.Cells(rowPos, "AJ").Value = "-"
            ws.Cells(rowPos, "AK").Value = "-"
            ws.Cells(rowPos, "AL").Value = "-"
            ws.Cells(rowPos, "AM").Value = "-"
            ws.Cells(rowPos, "AN").Value = "-"
            ws.Cells(rowPos, "AO").Value = "ACC"
            Debug.Print "AUTO ACC: " & currentStage & " Defect ID #" & defectSeq
            Exit Sub
        End If
    End If
    
    ' ===== LOGIC M?I: CHECK DEFECT CÓ DATA TH?C T? KHÔNG =====
    Dim hasRealData As Boolean
    hasRealData = (defect("Type") <> "-" And defect("Type") <> "")
    
    ' ===== LOGIC CU + M?I: R1 LOGIC =====
    If hasRealData Then
        ' CÓ DEFECT DATA TH?C T?
        If repairResult = "ACC" Then
            ' USER CH?N ACC CHO DEFECT NÀY
            ws.Cells(rowPos, "AI").Value = "-"
            ws.Cells(rowPos, "AJ").Value = "-"
            ws.Cells(rowPos, "AK").Value = "-"
            ws.Cells(rowPos, "AL").Value = "-"
            ws.Cells(rowPos, "AM").Value = "-"
            ws.Cells(rowPos, "AN").Value = "-"
            ws.Cells(rowPos, "AO").Value = "ACC"
            Debug.Print "Manual ACC: Defect ID #" & defectSeq
        Else
            ' V?N REJ - HI?N TH? THÔNG TIN
            ws.Cells(rowPos, "AI").Value = defect("Type")
            ws.Cells(rowPos, "AJ").Value = defect("Location")
            ws.Cells(rowPos, "AK").Value = defect("Length")
            ws.Cells(rowPos, "AL").Value = defect("Depth")
            ws.Cells(rowPos, "AM").Value = defect("Width")
            
            If IsNumeric(defect("Amp")) Then
                ws.Cells(rowPos, "AN").Value = Format(defect("Amp"), "0") & "%"
            Else
                ws.Cells(rowPos, "AN").Value = defect("Amp")
            End If
            
            ws.Cells(rowPos, "AO").Value = "REJ"
            Debug.Print "Repair REJ: Defect ID #" & defectSeq
        End If
    Else
        ' KHÔNG CÓ DATA (DEFECT ÐÃ ACC ? STAGE TRU?C)
        ws.Cells(rowPos, "AI").Value = "-"
        ws.Cells(rowPos, "AJ").Value = "-"
        ws.Cells(rowPos, "AK").Value = "-"
        ws.Cells(rowPos, "AL").Value = "-"
        ws.Cells(rowPos, "AM").Value = "-"
        ws.Cells(rowPos, "AN").Value = "-"
        ws.Cells(rowPos, "AO").Value = "ACC"
        Debug.Print "Previously ACC: Defect ID #" & defectSeq
    End If
End Sub



' ==============================
' HÀM SET EXAMINATION STAGE VÀO CELL AN14
' ==============================
Private Sub SetExaminationStage(ws As Object, stage As String)
    Dim examinationText As String
    
    Select Case UCase(Trim(stage))
        Case "NEW"
            examinationText = "New"
        Case "PWHT"
            examinationText = "After PWHT"
        Case Else
            If Left(UCase(Trim(stage)), 1) = "R" Then
                examinationText = "After Repair"
            Else
                examinationText = "New"
            End If
    End Select
    
    ws.Cells(14, "AN").Value = examinationText
    Debug.Print "Set examination stage: " & examinationText & " for stage: " & stage
End Sub
Private Sub DeleteNonRepairSheets(wbNew As Object, wsCtrl As Worksheet, sectionInput As String, stageInput As String)
    Dim repairCWs As Collection
    Dim i As Integer, j As Integer
    Dim ws As Object
    Dim sheetName As String
    Dim hasRepair As Boolean
    Dim cwStart As Integer, cwEnd As Integer
    
    Set repairCWs = GetFilteredRowsBySectionInput(wsCtrl, sectionInput, stageInput)
    
    Debug.Print "=== DELETING NON-REPAIR SHEETS ==="
    Debug.Print "Repair CWs found: " & repairCWs.count
    
    Application.DisplayAlerts = False
    
    For i = wbNew.Sheets.count To 1 Step -1
        Set ws = wbNew.Sheets(i)
        sheetName = ws.Name
        hasRepair = False
        
        ' Extract CW range from sheet name (e.g., "CW4-7" -> 4 to 7)
        If InStr(sheetName, "-") > 0 Then
            cwStart = Val(Mid(sheetName, InStr(sheetName, "CW") + 2, 2))
            cwEnd = Val(Mid(sheetName, InStr(sheetName, "-") + 1, 2))
        Else
            cwStart = Val(Mid(sheetName, InStr(sheetName, "CW") + 2, 2))
            cwEnd = cwStart
        End If
        
        Debug.Print "Sheet " & sheetName & " -> CW range " & cwStart & " to " & cwEnd
        
        ' Ki?m tra xem có CW nào trong range này có trong repair list không
        For j = 1 To repairCWs.count
            Dim repairCWNum As Integer
            repairCWNum = ExtractCWNumber(wsCtrl.Cells(repairCWs(j), 6).Value)
            
            ' Check n?u repair CW n?m trong range c?a sheet
            If repairCWNum >= cwStart And repairCWNum <= cwEnd Then
                hasRepair = True
                ' Rename sheet v?i CW d?u tiên có repair
                ws.Name = "CW" & Format(repairCWNum, "00") & stageInput
                Debug.Print "Kept and renamed: " & ws.Name
                Exit For
            End If
        Next j
        
        If Not hasRepair Then
            Debug.Print "Deleted: " & sheetName & " (no repair CWs in range)"
            ws.Delete
        End If
    Next i
    
    Application.DisplayAlerts = True
    
    Debug.Print "Cleanup completed. Remaining sheets: " & wbNew.Sheets.count
End Sub





Private Function FindDefectInRepairByID(currentDefects As Collection, defectID As Integer) As Variant
    ' Tìm xem defect ID này có trong current repair không
    ' N?u có: Return defect data
    ' N?u không: Return "-" (dã ACC ? stage tru?c)
    
    Dim emptyDefect As Object
    
    ' Check xem defect ID này còn t?n t?i trong current repair không
    If currentDefects.count >= defectID And defectID > 0 Then
        ' Có defect ? v? trí ID này
        Set FindDefectInRepairByID = currentDefects(defectID)
        Debug.Print "Defect ID #" & defectID & " found in current repair"
    Else
        ' Không có ? Ðã ACC ? stage tru?c
        Set emptyDefect = CreateObject("Scripting.Dictionary")
        emptyDefect("Type") = "-"
        emptyDefect("Location") = "-"
        emptyDefect("Length") = "-"
        emptyDefect("Depth") = "-"
        emptyDefect("Width") = "-"
        emptyDefect("Amp") = "-"
        Set FindDefectInRepairByID = emptyDefect
        Debug.Print "Defect ID #" & defectID & " was ACC in previous stage"
    End If
End Function

Private Sub RenumberRepairSheets(wbNew As Object, stageInput As String)
    Dim ws As Object
    Dim sheetNum As Integer
    Dim r As Long
    Dim cwCounter As Integer
    
    If Left(UCase(Trim(stageInput)), 1) <> "R" Then Exit Sub
    
    Debug.Print "=== RENUMBERING REPAIR SHEETS ==="
    
    sheetNum = 1
    For Each ws In wbNew.Sheets
        ' Ð?M L?I No. CHO T?NG CW TRONG SHEET
        cwCounter = 1
        For r = 23 To 36
            ' N?u có CW number (không ph?i BLANK và không tr?ng)
            If ws.Cells(r, "B").Value <> "" And ws.Cells(r, "B").Value <> "BLANK" Then
                ws.Cells(r, "B").Value = cwCounter
                cwCounter = cwCounter + 1
            End If
        Next r
        
        Debug.Print "Sheet " & ws.Name & ": " & (cwCounter - 1) & " CWs renumbered"
        sheetNum = sheetNum + 1
    Next ws
End Sub



