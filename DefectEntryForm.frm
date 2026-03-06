VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} DefectEntryForm 
   Caption         =   "DefectEntryForm"
   ClientHeight    =   5508
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   6768
   OleObjectBlob   =   "DefectEntryForm.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "DefectEntryForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private currentCW As Long
Private currentDefect As Long
Private totalCWs As Long
Private cwRows() As Long
Private ws As Worksheet

Private Sub UserForm_Initialize()
    Set ws = ThisWorkbook.Sheets("Control")
    Me.Caption = "Defect Entry Form"
    
    ' Set defaults
    txtTCG.Value = "80"
    txtHoPlus.Value = "3"
    OptionButton1.Value = True  ' Default 90
    lblResult.Caption = "REJ"   ' Default REJ
    btnToggleResult.Caption = "To ACC"
    lblResult.BackColor = RGB(255, 0, 0)
    lblResult.ForeColor = RGB(255, 255, 255)
    
    Call CalculateAmplitude
    Call UpdateNavigationButtons
    
    txtType.SetFocus
End Sub

' ==============================
' X BUTTON HANDLER - WITH CHOICE: ROLLBACK OR CLOSE
' ==============================
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then  ' X button clicked
        Dim response As VbMsgBoxResult
        
        response = MsgBox("Exit defect entry process?" & vbCrLf & vbCrLf & _
                         "Current: " & lblTitle.Caption & vbCrLf & _
                         "Progress: CW " & currentCW & " of " & totalCWs & vbCrLf & vbCrLf & _
                         "YES = Rollback all data (delete all rows)" & vbCrLf & _
                         "NO = Just close form (keep data)" & vbCrLf & _
                         "CANCEL = Continue working", _
                         vbYesNoCancel + vbQuestion + vbDefaultButton3, "Exit Options")
        
        Select Case response
            Case vbYes
                ' User wants to rollback - delete all data
                Cancel = 0  ' Allow close
                Call RollbackAllData
            Case vbNo
                ' User wants to just close - keep data
                Cancel = 0  ' Allow close
                MsgBox "Form closed. Data preserved." & vbCrLf & _
                       "You can double-click any weld to edit defects later.", vbInformation
            Case vbCancel
                ' User wants to continue working
                Cancel = 1  ' Prevent close
        End Select
    End If
End Sub

Private Sub RollbackAllData()
    ' Delete all created rows (works for New, Repair, PWHT)
    Dim i As Long, j As Long, temp As Long
    
    ' Sort rows descending to delete from bottom up
    Dim tempRows() As Long
    ReDim tempRows(1 To totalCWs)
    For i = 1 To totalCWs
        tempRows(i) = cwRows(i)
    Next i
    
    ' Simple bubble sort descending
    For i = 1 To totalCWs - 1
        For j = i + 1 To totalCWs
            If tempRows(i) < tempRows(j) Then
                temp = tempRows(i)
                tempRows(i) = tempRows(j)
                tempRows(j) = temp
            End If
        Next j
    Next i
    
    ' Delete rows from highest to lowest
    For i = 1 To totalCWs
        ws.Rows(tempRows(i)).Delete
    Next i
    
    MsgBox "Rollback completed!" & vbCrLf & _
           "All " & totalCWs & " rows have been deleted.", vbInformation, "Rollback Successful"
End Sub

' ==============================
' REALTIME AMPLITUDE CALCULATION
' ==============================
Private Sub txtTCG_Change()
    Call CalculateAmplitude
End Sub

Private Sub txtHoPlus_Change()
    Call CalculateAmplitude
End Sub

Private Sub CalculateAmplitude()
    Dim tcg As Double, hoPlus As Double, amplitude As Double
    
    If Not IsNumeric(txtTCG.Value) Or Not IsNumeric(txtHoPlus.Value) Then
        txtAmplitude.Value = ""
        txtAmplitude.BackColor = RGB(255, 200, 200)
        txtAmp.Value = ""
        Exit Sub
    End If
    
    tcg = CDbl(txtTCG.Value)
    hoPlus = CDbl(txtHoPlus.Value)
    amplitude = tcg * (10 ^ (hoPlus / 20))
    
    txtAmplitude.Value = Format(amplitude, "0.0")
    txtAmplitude.BackColor = RGB(200, 255, 200)
    txtAmp.Value = Format(amplitude, "0.0")
    
    ' UPDATE NAVIGATION AFTER AMP CALCULATION
    Call UpdateNavigationButtons
End Sub

' ==============================
' RESULT TOGGLE BUTTON
' ==============================
Private Sub btnToggleResult_Click()
    If lblResult.Caption = "REJ" Then
        lblResult.Caption = "ACC"
        btnToggleResult.Caption = "To REJ"
        lblResult.BackColor = RGB(255, 255, 255)
        lblResult.ForeColor = RGB(0, 0, 0)
    Else
        lblResult.Caption = "REJ"
        btnToggleResult.Caption = "To ACC"
        lblResult.BackColor = RGB(255, 0, 0)
        lblResult.ForeColor = RGB(255, 255, 255)
    End If
    
    ' UPDATE NAVIGATION AFTER RESULT TOGGLE
    Call UpdateNavigationButtons
End Sub

' ==============================
' OPTION BUTTON EVENTS
' ==============================
Private Sub OptionButton1_Click()
    ' UPDATE NAVIGATION WHEN GROUP SELECTED
    Call UpdateNavigationButtons
End Sub

Private Sub OptionButton2_Click()
    ' UPDATE NAVIGATION WHEN GROUP SELECTED
    Call UpdateNavigationButtons
End Sub

' ==============================
' REALTIME VALIDATION ON TEXT CHANGE
' ==============================
Private Sub txtType_Change()
    Call UpdateNavigationButtons
End Sub

Private Sub txtLoc_Change()
    Call UpdateNavigationButtons
End Sub

Private Sub txtLength_Change()
    Call UpdateNavigationButtons
End Sub

Private Sub txtDepth_Change()
    Call UpdateNavigationButtons
End Sub

Private Sub txtAmp_Change()
    Call UpdateNavigationButtons
End Sub

' ==============================
' ENTER KEY NAVIGATION
' ==============================
Private Sub txtType_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then txtLoc.SetFocus
End Sub

Private Sub txtLoc_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then txtLength.SetFocus
End Sub

Private Sub txtLength_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then txtDepth.SetFocus
End Sub

Private Sub txtDepth_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then OptionButton1.SetFocus
End Sub

Private Sub OptionButton1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then txtTCG.SetFocus
End Sub

Private Sub OptionButton2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then txtTCG.SetFocus
End Sub

Private Sub txtTCG_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then txtHoPlus.SetFocus
End Sub

Private Sub txtHoPlus_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then btnToggleResult.SetFocus
End Sub

' ==============================
' 4 NAVIGATION BUTTONS
' ==============================
Private Sub btnPrevCW_Click()
    Call SaveCurrentDefect
    If currentCW > 1 Then
        currentCW = currentCW - 1
        currentDefect = GetLastDefectNumberForCW(currentCW)
        If currentDefect = 0 Then currentDefect = 1
        Call LoadCurrentDefect
        Call UpdateFormTitle
        Call UpdateNavigationButtons
        txtType.SetFocus
    End If
End Sub

Private Sub btnPrevDefect_Click()
    Call SaveCurrentDefect
    If currentDefect > 1 Then
        ' Go to previous defect in same CW
        currentDefect = currentDefect - 1
        Call LoadCurrentDefect
        Call UpdateFormTitle
        Call UpdateNavigationButtons
        txtType.SetFocus
    ElseIf currentCW > 1 Then
        ' Go to previous CW, find last defect
        Dim targetCW As Long
        For targetCW = currentCW - 1 To 1 Step -1
            Dim lastDefectInCW As Long
            lastDefectInCW = GetLastDefectNumberForCW(targetCW)
            If lastDefectInCW > 0 Then
                currentCW = targetCW
                currentDefect = lastDefectInCW
                Call LoadCurrentDefect
                Call UpdateFormTitle
                Call UpdateNavigationButtons
                txtType.SetFocus
                Exit Sub
            End If
        Next targetCW
    End If
End Sub

Private Sub btnNextDefect_Click()
    Dim currentStage As String
    currentStage = GetCurrentStage()
    
    If HasValidDefectData() Then
        ' Ð? 7 THÔNG TIN ? LUU DEFECT REJ
        Call SaveCurrentDefect
    Else
        ' THI?U THÔNG TIN
        If Left(UCase(currentStage), 1) = "R" Then
            ' REPAIR ? GHI ACC
            Call SaveCurrentDefectAsACC
        Else
            ' NEW ? Không cho phép (nhung button dã b? hide nên không x?y ra)
            MsgBox "Please complete all 7 fields!", vbExclamation
            Exit Sub
        End If
    End If
    
    ' Chuy?n sang defect ti?p theo
    currentDefect = currentDefect + 1
    Call ClearForm
    Call UpdateFormTitle
    Call UpdateNavigationButtons
    txtType.SetFocus
End Sub

Private Function GetCurrentStage() As String
    ' Ki?m tra n?u cwRows chua du?c kh?i t?o ho?c currentCW = 0
    On Error Resume Next
    
    If currentCW = 0 Or currentCW > totalCWs Then
        GetCurrentStage = "New"  ' Default
        Exit Function
    End If
    
    If IsEmpty(cwRows) Then
        GetCurrentStage = "New"  ' Default
        Exit Function
    End If
    
    ' L?y stage t? row hi?n t?i
    GetCurrentStage = ws.Cells(cwRows(currentCW), 4).Value
    
    If GetCurrentStage = "" Then GetCurrentStage = "New"
    
    On Error GoTo 0
End Function



Private Sub btnNextCW_Click()
    If HasValidDefectData() Then
        Call SaveCurrentDefect
    End If
    
    Call SetCWResult(cwRows(currentCW), -1)
    
    ' FIXED: Handle last CW properly
    If currentCW >= totalCWs Then
        MsgBox "All CWs completed successfully!", vbInformation
        Me.Hide
        Exit Sub
    End If
    
    currentCW = currentCW + 1
    currentDefect = 1
    Call ClearForm
    Call UpdateFormTitle
    Call UpdateNavigationButtons
    txtType.SetFocus
End Sub

' ==============================
' VALIDATION FUNCTIONS
' ==============================
Private Function HasValidDefectData() As Boolean
    Dim hasGroup As Boolean
    hasGroup = (OptionButton1.Value = True Or OptionButton2.Value = True)
    
    HasValidDefectData = (Trim(txtType.Value) <> "" And Trim(txtLoc.Value) <> "" And _
                         Trim(txtLength.Value) <> "" And Trim(txtDepth.Value) <> "" And _
                         hasGroup And Trim(txtAmp.Value) <> "" And Trim(lblResult.Caption) <> "")
End Function

Private Sub HighlightMissingFields()
    ' Highlight missing fields in red
    If Trim(txtType.Value) = "" Then txtType.BackColor = RGB(255, 200, 200)
    If Trim(txtLoc.Value) = "" Then txtLoc.BackColor = RGB(255, 200, 200)
    If Trim(txtLength.Value) = "" Then txtLength.BackColor = RGB(255, 200, 200)
    If Trim(txtDepth.Value) = "" Then txtDepth.BackColor = RGB(255, 200, 200)
    If Trim(txtAmp.Value) = "" Then txtAmp.BackColor = RGB(255, 200, 200)
    
    ' Simple delay and reset
    DoEvents
    Application.Wait (Now + TimeValue("0:00:02"))
    
    ' Reset colors
    txtType.BackColor = vbWhite
    txtLoc.BackColor = vbWhite
    txtLength.BackColor = vbWhite
    txtDepth.BackColor = vbWhite
    txtAmp.BackColor = vbWhite
End Sub

' ==============================
' DATA MANAGEMENT FUNCTIONS
' ==============================
Private Sub SaveCurrentDefect()
    If Not HasValidDefectData() Then Exit Sub
    
    Dim startCol As Long, groupValue As String
    startCol = 16
    
    If OptionButton1.Value = True Then
        groupValue = "90"
    ElseIf OptionButton2.Value = True Then
        groupValue = "270"
    Else
        groupValue = "90"
    End If
    
    With ws
        .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 0).Value = txtType.Value
        .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 1).Value = txtLoc.Value
        .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 2).Value = txtLength.Value
        .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 3).Value = txtDepth.Value
        .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 4).Value = groupValue
        .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 5).Value = txtAmp.Value
        .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 6).Value = lblResult.Caption
    End With
End Sub

Private Sub LoadCurrentDefect()
    Dim startCol As Long, groupValue As String
    startCol = 16
    
    ' Check n?u cell tr?ng thì clear form, n?u có data thì load
    Dim hasExistingData As Boolean
    hasExistingData = (Trim(ws.Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 0).Value) <> "")
    
    If hasExistingData Then
        ' Load existing data
        With ws
            txtType.Value = .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 0).Value
            txtLoc.Value = .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 1).Value
            txtLength.Value = .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 2).Value
            txtDepth.Value = .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 3).Value
            groupValue = .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 4).Value
            txtAmp.Value = .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 5).Value
            lblResult.Caption = .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 6).Value
        End With
        
        If groupValue = "90" Then
            OptionButton1.Value = True
            OptionButton2.Value = False
        ElseIf groupValue = "270" Then
            OptionButton1.Value = False
            OptionButton2.Value = True
        Else
            OptionButton1.Value = True
            OptionButton2.Value = False
        End If
        
        If lblResult.Caption = "ACC" Then
            btnToggleResult.Caption = "To REJ"
            lblResult.BackColor = RGB(255, 255, 255)
            lblResult.ForeColor = RGB(0, 0, 0)
        Else
            btnToggleResult.Caption = "To ACC"
            lblResult.BackColor = RGB(255, 0, 0)
            lblResult.ForeColor = RGB(255, 255, 255)
        End If
    Else
        ' Clear form for new defect entry
        txtType.Value = ""
        txtLoc.Value = ""
        txtLength.Value = ""
        txtDepth.Value = ""
        txtAmp.Value = ""
        
        OptionButton1.Value = True
        OptionButton2.Value = False
        
        lblResult.Caption = "REJ"
        btnToggleResult.Caption = "To ACC"
        lblResult.BackColor = RGB(255, 0, 0)
        lblResult.ForeColor = RGB(255, 255, 255)
        
        txtTCG.Value = "80"
        txtHoPlus.Value = "3"
        Call CalculateAmplitude
    End If
    
    Call UpdateNavigationButtons
End Sub


Private Function GetLastDefectNumberForCW(ByVal cwIndex As Long) As Long
    Dim startCol As Long, defectNo As Long, lastDefect As Long
    startCol = 16
    lastDefect = 0
    
    For defectNo = 1 To 20
        Dim col As Long, validFields As Long
        validFields = 0
        
        For col = 0 To 6
            If ws.Cells(cwRows(cwIndex), startCol + (defectNo - 1) * 7 + col).Value <> "" Then
                validFields = validFields + 1
            End If
        Next col
        
        If validFields = 7 Then
            lastDefect = defectNo
        ElseIf validFields = 0 Then
            Exit For
        End If
    Next defectNo
    
    GetLastDefectNumberForCW = lastDefect
End Function

Private Sub UpdateFormTitle()
    Dim weldNo As String
    weldNo = ws.Cells(cwRows(currentCW), 6).Value
    lblTitle.Caption = weldNo & " - Defect " & currentDefect
End Sub

Private Sub UpdateNavigationButtons()
    ' Prev CW button
    btnPrevCW.Enabled = (currentCW > 1)
    
    ' Prev Defect button - Smart logic
    Dim hasPreviousDefects As Boolean
    hasPreviousDefects = False
    
    If currentDefect > 1 Then
        hasPreviousDefects = True
    ElseIf currentCW > 1 Then
        Dim checkCW As Long
        For checkCW = currentCW - 1 To 1 Step -1
            If GetLastDefectNumberForCW(checkCW) > 0 Then
                hasPreviousDefects = True
                Exit For
            End If
        Next checkCW
    End If
    
    btnPrevDefect.Enabled = hasPreviousDefects
    btnPrevDefect.Visible = hasPreviousDefects
    
    ' *** S?A ÐO?N NÀY ***
    ' Next Defect button - KI?M TRA STAGE
    Dim hasValidData As Boolean
    Dim currentStage As String
    hasValidData = HasValidDefectData()
    currentStage = GetCurrentStage()
    
    If Left(UCase(currentStage), 1) = "R" Then
        ' REPAIR: Luôn hi?n Next Defect
        btnNextDefect.Visible = True
        btnNextDefect.Enabled = True
        If hasValidData Then
            btnNextDefect.Caption = "Next Defect (Save REJ)"
        Else
            btnNextDefect.Caption = "Next Defect (Mark ACC)"
        End If
    Else
        ' NEW: Ch? hi?n khi d? 7 thông tin
        btnNextDefect.Visible = hasValidData
        btnNextDefect.Enabled = hasValidData
        If hasValidData Then
            btnNextDefect.Caption = "Next Defect"
        Else
            btnNextDefect.Caption = "Next Defect (Need all 7 fields)"
        End If
    End If
    
    ' Next CW button
    btnNextCW.Enabled = True
    If currentCW >= totalCWs Then
        btnNextCW.Caption = "Complete"
    Else
        btnNextCW.Caption = "Next CW"
    End If
    
    ' Skip All button
    btnSkipAll.Enabled = True
    btnSkipAll.Visible = True
    btnSkipAll.Caption = "Skip All (" & (totalCWs - currentCW + 1) & " remaining)"
End Sub



Private Sub SetCWResult(ByVal targetRow As Long, ByVal defectCount As Long)
    Dim actualDefectCount As Long
    
    If defectCount = -1 Then
        actualDefectCount = CountDefectsInRow(targetRow)
    Else
        actualDefectCount = defectCount
    End If
    
    With ws.Cells(targetRow, 13)
        .Font.Name = "Times New Roman"
        .Font.Size = 12
        .Font.Color = RGB(0, 0, 0)
        .Font.Bold = False
        
        If actualDefectCount = 0 Then
            .Value = "ACC"
            .Interior.ColorIndex = xlNone
        Else
            .Value = "REJ"
            .Interior.Color = RGB(255, 0, 0)
        End If
    End With
    
    ws.Cells(targetRow, 12).Value = actualDefectCount
    
    ' *** THÊM DÒNG NÀY ***
    Call UpdateTestingPercentage(targetRow)
End Sub

Private Function CountDefectsInRow(ByVal targetRow As Long) As Long
    Dim count As Long, defectNo As Long, col As Long
    Dim startCol As Long, validFields As Long
    
    startCol = 16
    count = 0
    
    For defectNo = 0 To 19
        validFields = 0
        
        For col = 0 To 6
            If ws.Cells(targetRow, startCol + defectNo * 7 + col).Value <> "" Then
                validFields = validFields + 1
            End If
        Next col
        
        If validFields = 7 Then count = count + 1
    Next defectNo
    
    CountDefectsInRow = count
End Function

Private Sub ClearForm()
    txtType.Value = ""
    txtLoc.Value = ""
    txtLength.Value = ""
    txtDepth.Value = ""
    OptionButton1.Value = True
    OptionButton2.Value = False
    txtAmp.Value = ""
    lblResult.Caption = "REJ"
    btnToggleResult.Caption = "To ACC"
    lblResult.BackColor = RGB(255, 0, 0)
    lblResult.ForeColor = RGB(255, 255, 255)
    
    txtTCG.Value = "80"
    txtHoPlus.Value = "3"
    Call CalculateAmplitude
    Call UpdateNavigationButtons
End Sub

Public Sub StartDefectEntry(ByVal cwRowArray As Variant, ByVal cwCount As Long)
    cwRows = cwRowArray
    totalCWs = cwCount
    currentCW = 1
    currentDefect = 1
    
    Call UpdateFormTitle
    Call UpdateNavigationButtons
    Me.Show
End Sub

' ==============================
' SKIP ALL BUTTON
' ==============================
Private Sub btnSkipAll_Click()
    Dim response As VbMsgBoxResult
    
    response = MsgBox("Skip defect entry for all remaining welds?" & vbCrLf & vbCrLf & _
                     "Current: " & lblTitle.Caption & vbCrLf & _
                     "Progress: CW " & currentCW & " of " & totalCWs & vbCrLf & vbCrLf & _
                     "?? All remaining welds will be set as ACC (0 defects)" & vbCrLf & _
                     "?? This action cannot be undone!", _
                     vbYesNo + vbQuestion + vbDefaultButton2, "?? Skip All Confirmation")
    
    If response = vbYes Then
        Call SkipAllRemainingWelds
        Me.Hide
    End If
End Sub

Private Sub SkipAllRemainingWelds()
    Dim i As Long, skippedCount As Long
    
    ' Save current defect if has valid data
    If HasValidDefectData() Then
        Call SaveCurrentDefect
    End If
    
    ' Set all remaining CWs as ACC with 0 defects
    skippedCount = 0
    For i = currentCW To totalCWs
        Call SetCWResult(cwRows(i), 0)  ' 0 defects = ACC
        Call UpdateTestingPercentage(cwRows(i))
        skippedCount = skippedCount + 1
    Next i
    
    MsgBox "? Skip All completed successfully!" & vbCrLf & vbCrLf & _
           "Skipped welds: " & skippedCount & vbCrLf & _
           "All set as: ACC (0 defects)" & vbCrLf & vbCrLf & _
           "You can still double-click any weld to edit defects later.", vbInformation, "Skip All Completed"
End Sub
Private Function GetCurrentRepairStage() As String
    ' L?y stage t? Control sheet d?a trên current row
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Control")
    GetCurrentRepairStage = ws.Cells(currentRowBeingProcessed, 4).Value ' Column D = Stage
End Function

Private Function ShouldAutoACCDefect() As Boolean
    Dim stage As String
    stage = GetCurrentRepairStage()
    
    If Left(UCase(stage), 1) = "R" Then
        Dim stageNum As Integer
        stageNum = Val(Mid(stage, 2, 1)) ' R1=1, R2=2, R3=3...
        ShouldAutoACCDefect = (stageNum > 1) ' R2, R3, R4... = True
    Else
        ShouldAutoACCDefect = False
    End If
End Function

Private Sub SaveCurrentDefectAsACC()
    Dim startCol As Long, groupValue As String
    startCol = 16
    
    ' Xác d?nh group value
    If OptionButton1.Value = True Then
        groupValue = "90"
    ElseIf OptionButton2.Value = True Then
        groupValue = "270"
    Else
        groupValue = "-"
    End If
    
    ' Luu v?i t?t c? field = "-" và result = "ACC"
    With ws
        .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 0).Value = "-"     ' Type
        .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 1).Value = "-"     ' Location
        .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 2).Value = "-"     ' Length
        .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 3).Value = "-"     ' Depth
        .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 4).Value = "-"     ' Group/Skew
        .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 5).Value = "-"     ' Amp
        .Cells(cwRows(currentCW), startCol + (currentDefect - 1) * 7 + 6).Value = "ACC"   ' Result
    End With
    
    Debug.Print "Saved defect " & currentDefect & " as ACC with dashes"
End Sub

