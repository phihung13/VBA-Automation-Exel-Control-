VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sheet1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
' ==============================
' DOUBLE-CLICK: Open defect form on weld rows
' RIGHT-CLICK: Always Excel menu
' ==============================
Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    Dim ws As Worksheet
    Dim weldNo As String
    
    Set ws = Me
    
    ' CHECK IF DOUBLE-CLICKED ON WELD ROW
    If Target.Row >= 5 And Target.Column <= 20 Then
        weldNo = ws.Cells(Target.Row, 6).Value  ' Column F = Weld No
        
        If weldNo <> "" And InStr(UCase(weldNo), "CW") > 0 Then  ' Has valid weld number
            Cancel = True  ' Prevent cell edit on double-click
            Call OpenSingleRowDefectForm(Target.Row)
        End If
    End If
End Sub

Sub OpenSingleRowDefectForm(ByVal r As Long)
    Dim singleRow(1 To 1) As Long
    singleRow(1) = r
    DefectEntryForm.StartDefectEntry singleRow, 1
End Sub

Private Sub Worksheet_Change(ByVal Target As Range)
    Dim ws As Worksheet
    Dim r As Long, c As Long
    
    Set ws = Me
    If Target.CountLarge > 1 Then Exit Sub
    
    r = Target.Row
    c = Target.Column
    
    Application.EnableEvents = False
    
    If c = 8 Or c = 9 Then
        If IsNumeric(ws.Cells(r, 8).Value) And IsNumeric(ws.Cells(r, 9).Value) Then
            ws.Cells(r, 10).Value = ws.Cells(r, 8).Value * ws.Cells(r, 9).Value / 100
        End If
    End If
    
    If c = 13 Then
        With Target
            .Font.Name = "Times New Roman"
            .Font.Size = 12
            .Font.Color = vbBlack
            .Font.Bold = False
            
            Select Case UCase(.Value)
                Case "ACC"
                    .Interior.ColorIndex = xlNone
                Case "REJ"
                    .Interior.Color = vbRed
                Case Else
                    .Interior.ColorIndex = xlNone
            End Select
        End With
    End If
    
    Application.EnableEvents = True
End Sub
