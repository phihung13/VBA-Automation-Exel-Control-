Attribute VB_Name = "Module1"
Option Explicit

' ==============================
' SECTION CONFIGURATION TYPE
' ==============================
Type SectionConfig
    SectionName As String
    FirstWeld As String
    LastWeld As String
    startRow As Long
    endRow As Long
End Type

' ==============================
' MODULE-LEVEL VARIABLES
' ==============================
Private sectionConfigs() As SectionConfig
Private configsInitialized As Boolean

' ==============================
' TESTING PERCENTAGE CONSTANTS
' ==============================
Const FIRST_LAST_NO_DEFECT_PCT As Double = 55
Const FIRST_LAST_ONE_DEFECT_PCT As Double = 75
Const FIRST_LAST_MULTI_DEFECT_PCT As Double = 100
Const MIDDLE_NO_DEFECT_PCT As Double = 30
Const MIDDLE_ONE_DEFECT_PCT As Double = 50
Const MIDDLE_MULTI_DEFECT_PCT As Double = 100
Const REPAIR_TESTING_PCT As Double = 100
Const PWHT_TESTING_PCT As Double = 100

' ==============================
' ? CONFIGURATION - CH? S?A ? ÐÂY! ?
' ==============================
Private Sub InitializeSectionConfigs()
    If configsInitialized Then Exit Sub
    
    ReDim sectionConfigs(1 To 8)
    
    ' BOT
    sectionConfigs(1).SectionName = "BOT"
    sectionConfigs(1).FirstWeld = "CW01"
    sectionConfigs(1).LastWeld = "CW06"
    sectionConfigs(1).startRow = 5
    sectionConfigs(1).endRow = 10
    
    ' MID1
    sectionConfigs(2).SectionName = "MID1"
    sectionConfigs(2).FirstWeld = "CW01"
    sectionConfigs(2).LastWeld = "CW06"
    sectionConfigs(2).startRow = 11
    sectionConfigs(2).endRow = 16
    
    ' MID2
    sectionConfigs(3).SectionName = "MID2"
    sectionConfigs(3).FirstWeld = "CW01"
    sectionConfigs(3).LastWeld = "CW08"
    sectionConfigs(3).startRow = 17
    sectionConfigs(3).endRow = 24
    
    ' MID3
    sectionConfigs(4).SectionName = "MID3"
    sectionConfigs(4).FirstWeld = "CW01"
    sectionConfigs(4).LastWeld = "CW09"
    sectionConfigs(4).startRow = 25
    sectionConfigs(4).endRow = 33
    
    ' MID4
    sectionConfigs(5).SectionName = "MID4"
    sectionConfigs(5).FirstWeld = "CW01"
    sectionConfigs(5).LastWeld = "CW09"
    sectionConfigs(5).startRow = 34
    sectionConfigs(5).endRow = 42
    
    ' MID5
    sectionConfigs(6).SectionName = "MID5"
    sectionConfigs(6).FirstWeld = "CW01"
    sectionConfigs(6).LastWeld = "CW09"
    sectionConfigs(6).startRow = 43
    sectionConfigs(6).endRow = 51
    
    ' MID6
    sectionConfigs(7).SectionName = "MID6"
    sectionConfigs(7).FirstWeld = "CW01"
    sectionConfigs(7).LastWeld = "CW10"
    sectionConfigs(7).startRow = 52
    sectionConfigs(7).endRow = 61
    
    ' TOP
    sectionConfigs(8).SectionName = "TOP"
    sectionConfigs(8).FirstWeld = "CW01"
    sectionConfigs(8).LastWeld = "CW13"
    sectionConfigs(8).startRow = 62
    sectionConfigs(8).endRow = 74
    
    configsInitialized = True
End Sub
' ==============================
' AUTO FUNCTIONS - KHÔNG C?N S?A!
' ==============================
Private Function FindSectionConfig(sectionType As String) As SectionConfig
    Call InitializeSectionConfigs
    
    Dim i As Integer
    Dim normalized As String
    
    ' Chu?n hóa input
    normalized = UCase(Trim(sectionType))
    normalized = Replace(normalized, " ", "")
    normalized = Replace(normalized, "MIDDLE", "MID")
    normalized = Replace(normalized, "BOTTOM", "BOT")
    normalized = Replace(normalized, "TBT(BOT)", "BOT")
    normalized = Replace(normalized, "TBT", "BOT")
    
    Debug.Print "FindSectionConfig: Input='" & sectionType & "' -> Normalized='" & normalized & "'"
    
    ' CH? DÙNG EXACT MATCH
    For i = 1 To UBound(sectionConfigs)
        If UCase(sectionConfigs(i).SectionName) = normalized Then
            Debug.Print "  ? MATCHED: " & sectionConfigs(i).SectionName & _
                        " (First=" & sectionConfigs(i).FirstWeld & _
                        ", Last=" & sectionConfigs(i).LastWeld & ")"
            FindSectionConfig = sectionConfigs(i)
            Exit Function
        End If
    Next i
    
    ' Không tìm th?y
    Debug.Print "  ? NO MATCH for: " & normalized
    FindSectionConfig.SectionName = ""
End Function

Function IsFirstOrLastWeld(ByVal cleanWeldNo As String, ByVal sectionType As String) As Boolean
    Dim cfg As SectionConfig
    Dim normalizedFirst As String
    Dim normalizedLast As String
    Dim normalizedInput As String
    
    cfg = FindSectionConfig(sectionType)
    
    If cfg.SectionName = "" Then
        IsFirstOrLastWeld = False
        Exit Function
    End If
    
    ' ? CHU?N HÓA T?T C? (b? s? 0 d?ng d?u)
    normalizedInput = NormalizeWeldNumber(cleanWeldNo)
    normalizedFirst = NormalizeWeldNumber(cfg.FirstWeld)
    normalizedLast = NormalizeWeldNumber(cfg.LastWeld)
    
    Debug.Print "  Comparing: '" & normalizedInput & "' vs First='" & normalizedFirst & "' or Last='" & normalizedLast & "'"
    
    IsFirstOrLastWeld = (UCase(normalizedInput) = UCase(normalizedFirst) Or UCase(normalizedInput) = UCase(normalizedLast))
End Function

' ? HÀM PH?: Chu?n hóa weld number (CW01 -> CW1)
Private Function NormalizeWeldNumber(ByVal weldNo As String) As String
    Dim result As String
    result = UCase(Trim(weldNo))
    
    If Left(result, 2) = "CW" Then
        Dim numPart As String
        numPart = Mid(result, 3)
        ' B? s? 0 d?ng d?u
        Do While Left(numPart, 1) = "0" And Len(numPart) > 1
            numPart = Mid(numPart, 2)
        Loop
        result = "CW" & numPart
    End If
    
    NormalizeWeldNumber = result
End Function


' ==============================
' TESTING PERCENTAGE FUNCTIONS
' ==============================
Function CalculateTestingPercentage(ByVal weldNo As String, ByVal defectCount As Long, ByVal sectionType As String) As Double
    Dim cleanWeldNo As String
    cleanWeldNo = UCase(weldNo)
    cleanWeldNo = Replace(Replace(Replace(Replace(Replace(cleanWeldNo, "R1", ""), "R2", ""), "R3", ""), "R4", ""), "PWHT", "")
    cleanWeldNo = Trim(cleanWeldNo)
    
    ' NORMALIZE: Remove leading zeros (CW014 -> CW14)
    If InStr(cleanWeldNo, "CW") = 1 Then
        Dim numPart As String
        numPart = Mid(cleanWeldNo, 3)
        Do While Left(numPart, 1) = "0" And Len(numPart) > 1
            numPart = Mid(numPart, 2)
        Loop
        cleanWeldNo = "CW" & numPart
    End If
    
    If IsFirstOrLastWeld(cleanWeldNo, sectionType) Then
        Select Case defectCount
            Case 0: CalculateTestingPercentage = FIRST_LAST_NO_DEFECT_PCT
            Case 1: CalculateTestingPercentage = FIRST_LAST_ONE_DEFECT_PCT
            Case Else: CalculateTestingPercentage = FIRST_LAST_MULTI_DEFECT_PCT
        End Select
    Else
        Select Case defectCount
            Case 0: CalculateTestingPercentage = MIDDLE_NO_DEFECT_PCT
            Case 1: CalculateTestingPercentage = MIDDLE_ONE_DEFECT_PCT
            Case Else: CalculateTestingPercentage = MIDDLE_MULTI_DEFECT_PCT
        End Select
    End If
    
    Debug.Print "Weld: " & weldNo & " -> " & cleanWeldNo & " (" & sectionType & ") - " & _
                IIf(IsFirstOrLastWeld(cleanWeldNo, sectionType), "First/Last", "Middle") & " - " & _
                defectCount & " defects = " & CalculateTestingPercentage & "%"
End Function


Sub UpdateTestingPercentage(ByVal rowNumber As Long)
    On Error GoTo ErrHandler
    
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("Control")
    Dim weldNo As String, sectionType As String, defectCount As Long
    Dim newTestPct As Double, weldLen As Double, newTestingLen As Double
    
    weldNo = ws.Cells(rowNumber, 6).Value
    sectionType = ws.Cells(rowNumber, 3).Value
    defectCount = ws.Cells(rowNumber, 12).Value
    weldLen = ws.Cells(rowNumber, 8).Value
    
    newTestPct = CalculateTestingPercentage(weldNo, defectCount, sectionType)
    newTestingLen = weldLen * newTestPct / 100
    
    ws.Cells(rowNumber, 9).Value = newTestPct
    ws.Cells(rowNumber, 10).Value = newTestingLen
    
    Debug.Print "Updated Row " & rowNumber & ": " & weldNo & " = " & newTestPct & "%"
    Exit Sub

ErrHandler:
    MsgBox "Error updating testing percentage for row " & rowNumber & ": " & Err.Description, vbExclamation
End Sub

' ==============================
' DYNAMIC SECTION ROW RANGE DETECTOR
' ==============================
Function GetSectionRowRange(ByVal sectionType As String, ByRef startRow As Long, ByRef endRow As Long) As Boolean
    Dim cfg As SectionConfig
    cfg = FindSectionConfig(sectionType)
    
    If cfg.SectionName = "" Then
        MsgBox "ERROR: Unknown section type '" & sectionType & "'", vbCritical
        GetSectionRowRange = False
        Exit Function
    End If
    
    startRow = cfg.startRow
    endRow = cfg.endRow
    
    ' Validation
    Dim wsGen As Worksheet
    Set wsGen = ThisWorkbook.Sheets("General")
    
    Dim dataFound As Boolean: dataFound = False
    Dim r As Long
    
    For r = startRow To endRow
        If Trim(wsGen.Cells(r, 2).Value) <> "" And Trim(wsGen.Cells(r, 3).Value) <> "" Then
            dataFound = True
            Debug.Print "FOUND: Row " & r & " has [" & wsGen.Cells(r, 2).Value & "] with weld " & wsGen.Cells(r, 3).Value
            Exit For
        End If
    Next r
    
    GetSectionRowRange = dataFound
    
    If dataFound Then
        Debug.Print "SUCCESS: " & sectionType & " range " & startRow & "-" & endRow & " has data"
    Else
        MsgBox "ERROR: No data found for '" & sectionType & "' in rows " & startRow & "-" & endRow, vbExclamation
        Debug.Print "FAILED: " & sectionType & " range " & startRow & "-" & endRow & " has no data"
    End If
End Function


' ==============================
' BUTTON [NEW] - CREATE NEW SECTION WITH DUPLICATE CHECK
' ==============================
Sub CreateNewSection()
    Dim wsCtrl As Worksheet, wsGen As Worksheet, wsMatrix As Worksheet
    Dim sectionID As String, fullID As String, examDate As Variant
    Dim sectionType As String
    Dim lastRow As Long, newRow As Long, r As Long
    Dim weldNo As String, thickPlate As Variant, weldLen As Variant, testPct As Double
    Dim testingLen As Double
    Dim logStamp As String
    Dim found As Range
    Dim matchFound As Boolean
    Dim weldRows() As Long
    Dim weldCount As Long
    Dim startRow As Long, endRow As Long
    Dim duplicateCheck As Boolean
    Dim choice As VbMsgBoxResult
    
    On Error GoTo ErrHandler
    
    Set wsCtrl = ThisWorkbook.Sheets("Control")
    Set wsGen = ThisWorkbook.Sheets("General")
    Set wsMatrix = ThisWorkbook.Sheets("Sec. ID Matrix")
    
    ' STEP 1: Input Section ID
    sectionID = InputBox("Enter Section ID (e.g. 1126):")
    If sectionID = "" Then Exit Sub
    fullID = "N" & sectionID & "-25"
    
    ' DUPLICATE CHECK FEATURE
    duplicateCheck = CheckSectionExists(fullID)
    If duplicateCheck = True Then
        choice = MsgBox("WARNING: Section " & fullID & " already exists!" & vbCrLf & vbCrLf & _
                       "Do you want to filter and view existing data?" & vbCrLf & vbCrLf & _
                       "YES = Filter and display this section" & vbCrLf & _
                       "NO = Exit", _
                       vbYesNo + vbExclamation + vbDefaultButton2, "Section Already Exists")
        
        If choice = vbYes Then
            Call FilterExistingSection(fullID)
        End If
        Exit Sub
    End If
    
    ' STEP 2: Find Section Type from Matrix (using Module2 function)
    sectionType = DetermineSectionType(sectionID)
    If sectionType = "" Then
        Exit Sub
    Else
        MsgBox "Found Section Type: " & sectionType, vbInformation
    End If
    
    ' STEP 3: Input Exam Date with auto format
    examDate = InputBox("Enter Date of Exam (dd/mm/yyyy):")
    If examDate = "" Then Exit Sub
    
    If InStr(examDate, "/") > 0 Then
        Dim dateParts As Variant
        dateParts = Split(examDate, "/")
        If UBound(dateParts) = 2 Then
            examDate = dateParts(1) & "/" & dateParts(0) & "/" & dateParts(2)
        End If
    End If
    
    ' STEP 4: Get Dynamic Row Range for Section Type
    If Not GetSectionRowRange(sectionType, startRow, endRow) Then
        Exit Sub
    End If
    
    MsgBox "Creating NEW section " & fullID & " (" & sectionType & ")" & vbCrLf & _
           "Processing welds from row " & startRow & " to " & endRow & _
           " (" & (endRow - startRow + 1) & " welds)" & vbCrLf & vbCrLf & _
           "DYNAMIC TESTING PERCENTAGE:" & vbCrLf & _
           "- First/Last CW: " & FIRST_LAST_NO_DEFECT_PCT & "% (0 defects)" & vbCrLf & _
           "- Middle CW: " & MIDDLE_NO_DEFECT_PCT & "% (0 defects)", vbInformation
    
    ' STEP 5: Create all CW rows with DYNAMIC TESTING PERCENTAGE
    logStamp = "Auto - " & Format(Now, "yyyy-mm-dd hh:nn:ss")
    matchFound = False
    weldCount = 0
    ReDim weldRows(1 To 100)
    
    For r = startRow To endRow
        If Trim(wsGen.Cells(r, 3).Value) <> "" Then
            matchFound = True
            weldNo = wsGen.Cells(r, 3).Value
            thickPlate = wsGen.Cells(r, 4).Value
            weldLen = wsGen.Cells(r, 5).Value
            
            ' CALCULATE DYNAMIC TESTING PERCENTAGE (0 defects initially)
            testPct = CalculateTestingPercentage(weldNo, 0, sectionType)
            testingLen = weldLen * testPct / 100
            
            lastRow = wsCtrl.Cells(wsCtrl.Rows.count, "A").End(xlUp).Row
            newRow = lastRow + 1
            
            weldCount = weldCount + 1
            weldRows(weldCount) = newRow
            
            With wsCtrl
                .Cells(newRow, 1).Value = logStamp
                .Cells(newRow, 2).Value = fullID
                .Cells(newRow, 3).Value = sectionType
                .Cells(newRow, 4).Value = "New"
                .Cells(newRow, 5).Value = examDate
                .Cells(newRow, 6).Value = weldNo
                .Cells(newRow, 7).Value = thickPlate
                .Cells(newRow, 8).Value = weldLen
                .Cells(newRow, 9).Value = testPct
                .Cells(newRow, 10).Value = testingLen
                .Cells(newRow, 11).Formula = "=SUM(R" & newRow & ",Y" & newRow & ",AF" & newRow & _
                                             ",AM" & newRow & ",AT" & newRow & ",BA" & newRow & _
                                             ",BH" & newRow & ",BO" & newRow & ",BV" & newRow & _
                                             ",CC" & newRow & ",CJ" & newRow & ",CQ" & newRow & _
                                             ",CX" & newRow & ",DE" & newRow & ",DL" & newRow & _
                                             ",DS" & newRow & ",DZ" & newRow & ",EG" & newRow & _
                                             ",EN" & newRow & ",EU" & newRow & ")"
                .Cells(newRow, 12).Value = 0
                .Cells(newRow, 13).Value = ""
                
                With .Cells(newRow, 13)
                    .Font.Name = "Times New Roman"
                    .Font.Size = 12
                    .Font.Color = vbBlack
                    .Font.Bold = False
                    .Interior.ColorIndex = xlNone
                End With
            End With
        End If
    Next r
    
    If Not matchFound Then
        MsgBox "ERROR: No weld data found for " & sectionType & " in rows " & startRow & "-" & endRow, vbCritical
        Exit Sub
    End If
    
    ' STEP 6: Launch UserForm for defect entry
    MsgBox "Section " & fullID & " created with " & weldCount & " welds." & vbCrLf & vbCrLf & _
           "Now launching defect entry form...", vbInformation
    
    ReDim Preserve weldRows(1 To weldCount)
    DefectEntryForm.StartDefectEntry weldRows, weldCount
    
    MsgBox "SUCCESS: Section " & fullID & " (" & sectionType & ") completed!", vbInformation
    
    Exit Sub
    
ErrHandler:
    MsgBox "Error in CreateNewSection: " & Err.Description, vbCritical
End Sub

' ==============================
' BUTTON [UPDATE] - REPAIR/PWHT SELECTOR
' ==============================
Sub UpdateSection()
    Dim choice As VbMsgBoxResult
    
    choice = MsgBox("Select update type:" & vbCrLf & vbCrLf & _
                   "YES = Repair (R1, R2, R3...)" & vbCrLf & _
                   "NO = PWHT" & vbCrLf & _
                   "CANCEL = Exit", _
                   vbYesNoCancel + vbQuestion, "Update Type Selection")
    
    Select Case choice
        Case vbYes
            Call ProcessRepairUpdate
        Case vbNo
            Call GeneratePWHT
        Case vbCancel
            Exit Sub
    End Select
End Sub

' ==============================
' REPAIR UPDATE PROCESSOR - DYNAMIC VERSION
' ==============================
Sub ProcessRepairUpdate()
    Dim ws As Worksheet, wsGen As Worksheet
    Dim sectionID As String, fullID As String, sectionType As String
    Dim lastRow As Long, r As Long
    Dim rejWelds As String, rejCount As Long
    Dim currentStage As String, nextStage As String
    Dim choice As VbMsgBoxResult
    
    Set ws = ThisWorkbook.Sheets("Control")
    Set wsGen = ThisWorkbook.Sheets("General")
    
    sectionID = InputBox("Enter Section ID for Repair Update:")
    If sectionID = "" Then Exit Sub
    fullID = "N" & sectionID & "-25"
    
    lastRow = ws.Cells(ws.Rows.count, "A").End(xlUp).Row
    sectionType = ""
    For r = 5 To lastRow
        If ws.Cells(r, 2).Value = fullID Then
            sectionType = ws.Cells(r, 3).Value
            Exit For
        End If
    Next r
    
    If sectionType = "" Then
        MsgBox "ERROR: Cannot find section " & fullID, vbExclamation
        Exit Sub
    End If
    
    currentStage = "New"
    For r = 5 To lastRow
        If ws.Cells(r, 2).Value = fullID Then
            If ws.Cells(r, 4).Value <> "New" And Left(ws.Cells(r, 4).Value, 1) = "R" Then
                If Val(Mid(ws.Cells(r, 4).Value, 2)) > Val(Mid(currentStage, 2)) Or currentStage = "New" Then
                    currentStage = ws.Cells(r, 4).Value
                End If
            End If
        End If
    Next r
    
    If currentStage = "New" Then
        nextStage = "R1"
    ElseIf Left(currentStage, 1) = "R" Then
        nextStage = "R" & (Val(Mid(currentStage, 2)) + 1)
    End If
    
    rejWelds = ""
    rejCount = 0
    For r = 5 To lastRow
        If ws.Cells(r, 2).Value = fullID And ws.Cells(r, 4).Value = currentStage And ws.Cells(r, 13).Value = "REJ" Then
            rejWelds = rejWelds & ws.Cells(r, 6).Value & ", "
            rejCount = rejCount + 1
        End If
    Next r
    
    If rejCount = 0 Then
        MsgBox "No REJ welds found in " & currentStage & " stage for section " & sectionID, vbInformation
        Exit Sub
    End If
    
    rejWelds = Left(rejWelds, Len(rejWelds) - 2)
    
    choice = MsgBox("Found " & rejCount & " REJ welds in " & currentStage & " stage:" & vbCrLf & vbCrLf & _
                   rejWelds & vbCrLf & vbCrLf & _
                   "Create " & nextStage & " repair stages?", _
                   vbYesNo + vbQuestion, "Repair Confirmation")
    
    If choice = vbYes Then
        Call CreateRepairStagesEnhanced(fullID, currentStage, nextStage, sectionType)
    End If
End Sub

Sub CreateRepairStagesEnhanced(ByVal fullID As String, ByVal fromStage As String, ByVal toStage As String, ByVal sectionType As String)
    Dim ws As Worksheet, wsGen As Worksheet
    Dim lastRow As Long, r As Long, newRow As Long
    Dim defectQty As Long, weldLen As Double, testPct As Double, testingLen As Double
    Dim newWeldNo As String, logStamp As String, originalWeldNo As String
    Dim createdCount As Long, thickPlate As Variant
    Dim repairRows() As Long, repairCount As Long
    Dim accRows() As Long, accCount As Long
    Dim startRow As Long, endRow As Long
    Dim baseWeldNo As String
    Dim currentStageNum As Integer, nextStageNum As Integer
    Dim summaryMsg As String
    Dim i As Integer
    
    Set ws = ThisWorkbook.Sheets("Control")
    Set wsGen = ThisWorkbook.Sheets("General")
    lastRow = ws.Cells(ws.Rows.count, "A").End(xlUp).Row
    createdCount = 0
    repairCount = 0
    accCount = 0
    logStamp = "Auto - " & Format(Now, "yyyy-mm-dd hh:nn:ss")
    ReDim repairRows(1 To 100)
    ReDim accRows(1 To 100)
    
    ' XÁC Ð?NH STAGE NUMBERS
    If Left(UCase(toStage), 1) = "R" Then
        nextStageNum = Val(Mid(toStage, 2, 1))
    End If
    
    If Not GetSectionRowRange(sectionType, startRow, endRow) Then
        MsgBox "Cannot find section data for thick plate lookup", vbExclamation
        Exit Sub
    End If
    
    For r = 5 To lastRow
        If ws.Cells(r, 2).Value = fullID And ws.Cells(r, 4).Value = fromStage And ws.Cells(r, 13).Value = "REJ" Then
            originalWeldNo = ws.Cells(r, 6).Value
            defectQty = ws.Cells(r, 12).Value
            
            baseWeldNo = originalWeldNo
            If InStr(baseWeldNo, "R1") > 0 Then baseWeldNo = Replace(baseWeldNo, "R1", "")
            If InStr(baseWeldNo, "R2") > 0 Then baseWeldNo = Replace(baseWeldNo, "R2", "")
            If InStr(baseWeldNo, "R3") > 0 Then baseWeldNo = Replace(baseWeldNo, "R3", "")
            If InStr(baseWeldNo, "R4") > 0 Then baseWeldNo = Replace(baseWeldNo, "R4", "")
            If InStr(baseWeldNo, "R5") > 0 Then baseWeldNo = Replace(baseWeldNo, "R5", "")
            If InStr(baseWeldNo, "PWHT") > 0 Then baseWeldNo = Replace(baseWeldNo, "PWHT", "")
            
            Dim weldChoice As VbMsgBoxResult
            
            ' LOGIC CHÍNH: AUTO ACC CHO R2, R3, R4...
            If nextStageNum > 1 Then
                weldChoice = vbYes
                MsgBox "AUTO ACC: " & originalWeldNo & " -> " & toStage & " (Next repair stage automatically ACC)", vbInformation
            Else
                weldChoice = MsgBox("Result for " & originalWeldNo & " -> " & toStage & ":" & vbCrLf & vbCrLf & _
                                   "Original defects: " & defectQty & vbCrLf & _
                                   "Repair length: " & (defectQty * 300) & "mm" & vbCrLf & _
                                   "Base weld: " & baseWeldNo & vbCrLf & vbCrLf & _
                                   "YES = ACC (No defects)" & vbCrLf & _
                                   "NO = REJ (Has defects)" & vbCrLf & _
                                   "CANCEL = Skip", _
                                   vbYesNoCancel + vbQuestion + vbDefaultButton1, "Repair Result")
            End If
            
            If weldChoice = vbCancel Then GoTo NextWeld
            
            thickPlate = ""
            Dim lookupR As Long
            For lookupR = startRow To endRow
                If Trim(UCase(wsGen.Cells(lookupR, 3).Value)) = UCase(baseWeldNo) Then
                    thickPlate = wsGen.Cells(lookupR, 4).Value
                    Exit For
                End If
            Next lookupR
            
            If thickPlate = "" Then
                MsgBox "WARNING: Cannot find thick plate for " & baseWeldNo & vbCrLf & _
                       "Using original value", vbExclamation
                thickPlate = ws.Cells(r, 7).Value
            End If
            
            weldLen = defectQty * 300
            If weldLen = 0 Then weldLen = ws.Cells(r, 8).Value
            
            testPct = REPAIR_TESTING_PCT
            testingLen = weldLen
            
            newWeldNo = baseWeldNo & toStage
            
            newRow = ws.Cells(ws.Rows.count, "A").End(xlUp).Row + 1
            ws.Rows(r).Copy ws.Rows(newRow)
            
            With ws
                .Cells(newRow, 1).Value = logStamp
                .Cells(newRow, 4).Value = toStage
                .Cells(newRow, 6).Value = newWeldNo
                .Cells(newRow, 7).Value = thickPlate
                .Cells(newRow, 8).Value = weldLen
                .Cells(newRow, 9).Value = testPct
                .Cells(newRow, 10).Value = testingLen
                .Cells(newRow, 11).Formula = "=SUM(R" & newRow & ",Y" & newRow & ",AF" & newRow & _
                                             ",AM" & newRow & ",AT" & newRow & ",BA" & newRow & _
                                             ",BH" & newRow & ",BO" & newRow & ",BV" & newRow & _
                                             ",CC" & newRow & ",CJ" & newRow & ",CQ" & newRow & _
                                             ",CX" & newRow & ",DE" & newRow & ",DL" & newRow & _
                                             ",DS" & newRow & ",DZ" & newRow & ",EG" & newRow & _
                                             ",EN" & newRow & ",EU" & newRow & ")"
                .Cells(newRow, 12).Value = 0
                
                If weldChoice = vbYes Then
                    .Cells(newRow, 13).Value = "ACC"
                    .Range(.Cells(newRow, 16), .Cells(newRow, 155)).Value = "-"
                    
                    With .Cells(newRow, 13)
                        .Font.Name = "Times New Roman"
                        .Font.Size = 12
                        .Font.Color = vbBlack
                        .Font.Bold = False
                        .Interior.ColorIndex = xlNone
                    End With
                    
                    accCount = accCount + 1
                    accRows(accCount) = newRow
                    MsgBox newWeldNo & " completed as ACC", vbInformation
                Else
                    .Cells(newRow, 13).Value = ""
                    With .Cells(newRow, 13)
                        .Font.Name = "Times New Roman"
                        .Font.Size = 12
                        .Font.Color = vbBlack
                        .Font.Bold = False
                        .Interior.ColorIndex = xlNone
                    End With
                    repairCount = repairCount + 1
                    repairRows(repairCount) = newRow
                    MsgBox newWeldNo & " created as REJ", vbInformation
                End If
                
                .Range(.Cells(newRow, 16), .Cells(newRow, 155)).ClearContents
            End With
            
            createdCount = createdCount + 1
            
NextWeld:
        End If
    Next r
    
    ' HI?N TH? SUMMARY HOÀN CH?NH
    summaryMsg = "REPAIR " & toStage & " SUMMARY:" & vbCrLf & String(30, "=") & vbCrLf
    
    If accCount > 0 Then
        summaryMsg = summaryMsg & "ACC WELDS: " & accCount & vbCrLf
        For i = 1 To accCount
            summaryMsg = summaryMsg & "  Row " & accRows(i) & ": " & ws.Cells(accRows(i), 6).Value & " - ACC" & vbCrLf
        Next i
        summaryMsg = summaryMsg & vbCrLf
    End If
    
    If repairCount > 0 Then
        summaryMsg = summaryMsg & "REJ WELDS: " & repairCount & vbCrLf
        For i = 1 To repairCount
            summaryMsg = summaryMsg & "  Row " & repairRows(i) & ": " & ws.Cells(repairRows(i), 6).Value & " - REJ" & vbCrLf
        Next i
        summaryMsg = summaryMsg & vbCrLf
        
        MsgBox "Launching defect entry form for " & repairCount & " REJ repairs...", vbInformation
        ReDim Preserve repairRows(1 To repairCount)
        DefectEntryForm.StartDefectEntry repairRows, repairCount
    End If
    
    summaryMsg = summaryMsg & String(30, "=")
    MsgBox summaryMsg, vbInformation, "Repair Complete"
    
    MsgBox "SUCCESS: Created " & createdCount & " " & toStage & " repairs!" & vbCrLf & _
           "ACC: " & accCount & " | REJ: " & repairCount, vbInformation
End Sub



' ==============================
' BUTTON [PWHT]
' ==============================
Sub GeneratePWHT()
    Dim ws As Worksheet, wsMatrix As Worksheet, wsGen As Worksheet
    Dim sectionID As String, fullID As String, examDate As Variant
    Dim weldNo As String, WeldLength As Variant, thickPlate As Variant
    Dim sectionType As String
    Dim lastRow As Long, newRow As Long
    Dim logStamp As String
    Dim found As Range
    Dim allRows() As Long, rejRows() As Long
    Dim allCount As Long, rejCount As Long, accCount As Long
    Dim startRow As Long, endRow As Long
    
    Set ws = ThisWorkbook.Sheets("Control")
    Set wsMatrix = ThisWorkbook.Sheets("Sec. ID Matrix")
    Set wsGen = ThisWorkbook.Sheets("General")
    
    allCount = 0
    rejCount = 0
    accCount = 0
    ReDim allRows(1 To 100)
    ReDim rejRows(1 To 100)
    
    Do
        If allCount = 0 Then
            sectionID = InputBox("Enter Section ID for PWHT (e.g. 1126):")
            If sectionID = "" Then Exit Sub
            fullID = "N" & sectionID & "-25"
            
            sectionType = DetermineSectionType(sectionID)
            If sectionType = "" Then
                Exit Sub
            Else
                MsgBox "Found Section Type: " & sectionType, vbInformation
            End If
            
            If Not GetSectionRowRange(sectionType, startRow, endRow) Then
                Exit Sub
            End If
            
            examDate = InputBox("Enter Date of Exam (dd/mm/yyyy):")
            If examDate = "" Then Exit Sub
            
            If InStr(examDate, "/") > 0 Then
                Dim dateParts As Variant
                dateParts = Split(examDate, "/")
                If UBound(dateParts) = 2 Then
                    examDate = dateParts(1) & "/" & dateParts(0) & "/" & dateParts(2)
                End If
            End If
        End If
        
        weldNo = InputBox("Enter Weld No (e.g. CW01):")
        If weldNo = "" Then Exit Do
        
        thickPlate = ""
        Dim lookupR As Long
        For lookupR = startRow To endRow
            If Trim(UCase(wsGen.Cells(lookupR, 3).Value)) = UCase(weldNo) Then
                thickPlate = wsGen.Cells(lookupR, 4).Value
                Exit For
            End If
        Next lookupR
        
        If thickPlate = "" Then
            MsgBox "ERROR: Cannot find Thick Plate for " & weldNo, vbExclamation
            GoTo NextWeld
        End If
        
        MsgBox "Found: " & weldNo & " | Thick Plate: " & thickPlate & "mm", vbInformation
        
        WeldLength = InputBox("Enter Weld Length (mm) for " & weldNo & "PWHT:")
        If WeldLength = "" Or Not IsNumeric(WeldLength) Then Exit Do
        WeldLength = CDbl(WeldLength)
        
        Dim resultChoice As VbMsgBoxResult
        resultChoice = MsgBox("Result for " & weldNo & "PWHT:" & vbCrLf & vbCrLf & _
                             "Length: " & WeldLength & "mm" & vbCrLf & _
                             "Thick Plate: " & thickPlate & "mm" & vbCrLf & vbCrLf & _
                             "YES = ACC | NO = REJ | CANCEL = Skip", _
                             vbYesNoCancel + vbQuestion + vbDefaultButton1, "PWHT Result")
        
        If resultChoice = vbCancel Then GoTo NextWeld
        
        logStamp = "Auto - " & Format(Now, "yyyy-mm-dd hh:nn:ss")
        lastRow = ws.Cells(ws.Rows.count, "A").End(xlUp).Row
        newRow = lastRow + 1
        
        allCount = allCount + 1
        allRows(allCount) = newRow
        
        With ws
            .Cells(newRow, 1).Value = logStamp
            .Cells(newRow, 2).Value = fullID
            .Cells(newRow, 3).Value = sectionType
            .Cells(newRow, 4).Value = "PWHT"
            .Cells(newRow, 5).Value = examDate
            .Cells(newRow, 6).Value = weldNo & "PWHT"
            .Cells(newRow, 7).Value = thickPlate
            .Cells(newRow, 8).Value = WeldLength
            .Cells(newRow, 9).Value = PWHT_TESTING_PCT
            .Cells(newRow, 10).Value = WeldLength
            .Cells(newRow, 11).Formula = "=SUM(R" & newRow & ",Y" & newRow & ",AF" & newRow & _
                                         ",AM" & newRow & ",AT" & newRow & ",BA" & newRow & _
                                         ",BH" & newRow & ",BO" & newRow & ",BV" & newRow & _
                                         ",CC" & newRow & ",CJ" & newRow & ",CQ" & newRow & _
                                         ",CX" & newRow & ",DE" & newRow & ",DL" & newRow & _
                                         ",DS" & newRow & ",DZ" & newRow & ",EG" & newRow & _
                                         ",EN" & newRow & ",EU" & newRow & ")"
            .Cells(newRow, 12).Value = 0
            
            If resultChoice = vbYes Then
                .Cells(newRow, 13).Value = "ACC"
                With .Cells(newRow, 13)
                    .Font.Name = "Times New Roman"
                    .Font.Size = 12
                    .Font.Color = vbBlack
                    .Font.Bold = False
                    .Interior.ColorIndex = xlNone
                End With
                accCount = accCount + 1
                MsgBox weldNo & "PWHT completed as ACC", vbInformation
            Else
                .Cells(newRow, 13).Value = ""
                With .Cells(newRow, 13)
                    .Font.Name = "Times New Roman"
                    .Font.Size = 12
                    .Font.Color = vbBlack
                    .Font.Bold = False
                    .Interior.ColorIndex = xlNone
                End With
                rejCount = rejCount + 1
                rejRows(rejCount) = newRow
                MsgBox weldNo & "PWHT created as REJ", vbInformation
            End If
        End With
        
NextWeld:
        Dim addMore As VbMsgBoxResult
        addMore = MsgBox("Add another PWHT weld?", vbYesNo + vbQuestion, "Continue")
        If addMore = vbNo Then Exit Do
    Loop
    
    If rejCount > 0 Then
        MsgBox "Launching defect entry for " & rejCount & " REJ welds...", vbInformation
        ReDim Preserve rejRows(1 To rejCount)
        DefectEntryForm.StartDefectEntry rejRows, rejCount
        MsgBox "PWHT completed! ACC: " & accCount & " | REJ: " & rejCount, vbInformation
    Else
        MsgBox "PWHT completed! All " & accCount & " welds as ACC", vbInformation
    End If
End Sub

' ==============================
' HELPER FUNCTIONS
' ==============================
Public Sub ResetFieldColors()
    On Error Resume Next
    With DefectEntryForm
        .txtType.BackColor = vbWhite
        .txtLoc.BackColor = vbWhite
        .txtLength.BackColor = vbWhite
        .txtDepth.BackColor = vbWhite
        .txtAmp.BackColor = vbWhite
    End With
End Sub

Function CheckSectionExists(ByVal fullID As String) As Boolean
    Dim wsCtrl As Worksheet
    Dim lastRow As Long, r As Long
    
    Set wsCtrl = ThisWorkbook.Sheets("Control")
    lastRow = wsCtrl.Cells(wsCtrl.Rows.count, "A").End(xlUp).Row
    
    For r = 2 To lastRow
        If Trim(wsCtrl.Cells(r, 2).Value) = Trim(fullID) Then
            CheckSectionExists = True
            Exit Function
        End If
    Next r
    
    CheckSectionExists = False
End Function

Sub FilterExistingSection(ByVal fullID As String)
    Dim wsCtrl As Worksheet
    Dim lastRow As Long, r As Long
    Dim foundRows As String
    Dim foundCount As Long, firstRow As Long
    
    Set wsCtrl = ThisWorkbook.Sheets("Control")
    wsCtrl.Activate
    
    lastRow = wsCtrl.Cells(wsCtrl.Rows.count, "A").End(xlUp).Row
    foundCount = 0
    foundRows = ""
    firstRow = 0
    
    For r = 2 To lastRow
        If Trim(wsCtrl.Cells(r, 2).Value) = Trim(fullID) Then
            foundCount = foundCount + 1
            If firstRow = 0 Then firstRow = r
            foundRows = foundRows & "Row " & r & ", "
        End If
    Next r
    
    If foundCount > 0 Then
        foundRows = Left(foundRows, Len(foundRows) - 2)
        MsgBox "Found " & foundCount & " rows: " & foundRows, vbInformation
        wsCtrl.Cells(firstRow, 1).Select
        wsCtrl.Rows(firstRow & ":" & firstRow).Select
    Else
        MsgBox "No data found for " & fullID, vbExclamation
    End If
End Sub

Sub TestMID1MID2()
    Dim startRow As Long, endRow As Long
    Debug.Print "=== TEST MID1 ==="
    If GetSectionRowRange("MID1", startRow, endRow) Then
        Debug.Print "MID1 SUCCESS: " & startRow & " to " & endRow
    End If
    Debug.Print "=== TEST MID2 ==="
    If GetSectionRowRange("MID2", startRow, endRow) Then
        Debug.Print "MID2 SUCCESS: " & startRow & " to " & endRow
    End If
End Sub
