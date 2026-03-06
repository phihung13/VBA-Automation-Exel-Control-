VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmIntro 
   Caption         =   "HITECH NDT CO.,LTD"
   ClientHeight    =   3720
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   6372
   OleObjectBlob   =   "frmIntro.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmIntro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Khai báo Sleep API (64-bit)
#If VBA7 Then
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As LongPtr)
#Else
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

Option Explicit
Dim RunAnimation As Boolean
Dim Direction As Integer
Dim TopMin As Single, TopMax As Single

Private Sub Image1_BeforeDragOver(ByVal Cancel As MSForms.ReturnBoolean, ByVal data As MSForms.DataObject, ByVal X As Single, ByVal Y As Single, ByVal DragState As MSForms.fmDragState, ByVal Effect As MSForms.ReturnEffect, ByVal Shift As Integer)

End Sub

Private Sub Label2_Click()

End Sub

Private Sub UserForm_Activate()
    RunAnimation = True
    Direction = 10
    
    ' Gi?i h?n vùng nh?y (thay s? theo v? trí logo c?a b?n)
    TopMin = Me.Image1.top - 6
    TopMax = Me.Image1.top + 10
    
    AnimateLogo
End Sub

Private Sub AnimateLogo()
    If Not RunAnimation Then Exit Sub
    
    ' Nh?y lên xu?ng
    Me.Image1.top = Me.Image1.top + Direction
    
    ' Ð?i chi?u khi ch?m biên
    If Me.Image1.top >= TopMax Then Direction = -1
    If Me.Image1.top <= TopMin Then Direction = 1
    
    DoEvents
    Sleep 30
    
    ' G?i l?i chính nó d? l?p vô h?n
    AnimateLogo
End Sub

Private Sub CommandButton1_Click()
    ' T?t animation
    RunAnimation = False
    
    ' M? toàn b? sheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Sheets
        ws.Visible = xlSheetVisible
    Next ws
    
    ' Hi?n Excel + focus vào sheet Control
    Application.Visible = True
    ThisWorkbook.Sheets("Control").Activate
    
    ' T?t Intro
    Unload Me
End Sub


Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    ' N?u ngu?i dùng b?m nút X (Close)
    If CloseMode = vbFormControlMenu Then
        RunAnimation = False
        Cancel = False
        ThisWorkbook.Close SaveChanges:=False   ' Ðóng file Excel
        Application.Quit                        ' Thoát h?n Excel
    End If
End Sub


