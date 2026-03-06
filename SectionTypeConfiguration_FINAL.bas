
' ==================================================================================
' MODULE: SectionTypeConfiguration
' Cấu hình Section Type và CW Grouping cho dự án
' ==================================================================================

Option Explicit

' ==================================================================================
' SECTION 1: ĐỊNH NGHĨA SECTION TYPES
' ==================================================================================

Public Const SECTION_TYPE_BOT As String = "BOT"
Public Const SECTION_TYPE_MID1 As String = "MID1"
Public Const SECTION_TYPE_MID2 As String = "MID2"
Public Const SECTION_TYPE_MID3 As String = "MID3"
Public Const SECTION_TYPE_MID4 As String = "MID4"
Public Const SECTION_TYPE_MID5 As String = "MID5"
Public Const SECTION_TYPE_MID6 As String = "MID6"
Public Const SECTION_TYPE_TOP As String = "TOP"

' ==================================================================================
' SECTION 2: CW GROUPING CONFIGURATION
' ==================================================================================
' Format: "SheetName|CWStart|CWEnd"
' Sheet name có dấu "-" (VD: CW4-5), Named Range có dấu "_" (VD: BOT_CW4_5)
' ==================================================================================

' --- BOT (Bottom) --- 7 CWs
Private Const BOT_GROUPS As String = _
    "CW1|1|1," & _
    "CW2|2|2," & _
    "CW3|3|3," & _
    "CW4-5|4|5," & _
    "CW6|6|6," & _
    "CW7|7|7"

' --- MID1 (Middle 1) --- 6 CWs
Private Const MID1_GROUPS As String = _
    "CW1|1|1," & _
    "CW2-5|2|5," & _
    "CW6|6|6"

' --- MID2 (Middle 2) --- 8 CWs
Private Const MID2_GROUPS As String = _
    "CW1|1|1," & _
    "CW2-4|2|4," & _
    "CW5-7|5|7," & _
    "CW8|8|8"

' --- MID3 (Middle 3) --- 9 CWs
Private Const MID3_GROUPS As String = _
    "CW1|1|1," & _
    "CW2-8|2|8," & _
    "CW9|9|9"

' --- MID4 (Middle 4) --- 9 CWs ★ SECTION 1282 ★
Private Const MID4_GROUPS As String = _
    "CW1|1|1," & _
    "CW2-8|2|8," & _
    "CW9|9|9"

' --- MID5 (Middle 5) --- 9 CWs
Private Const MID5_GROUPS As String = _
    "CW1|1|1," & _
    "CW2-7|2|7," & _
    "CW8|8|8," & _
    "CW9|9|9"

' --- MID6 (Middle 6) --- 10 CWs
Private Const MID6_GROUPS As String = _
    "CW1|1|1," & _
    "CW2|2|2," & _
    "CW3-8|3|8," & _
    "CW9|9|9," & _
    "CW10|10|10"

' --- TOP --- 13 CWs
Private Const TOP_GROUPS As String = _
    "CW1|1|1," & _
    "CW2-7|2|7," & _
    "CW8-11|8|11," & _
    "CW12|12|12," & _
    "CW13|13|13"

' ==================================================================================
' SECTION 3: TOTAL CW COUNT PER SECTION TYPE
' ==================================================================================

Public Function GetSectionCWCount(sectionType As String) As Integer
    Select Case UCase(Trim(sectionType))
        Case "BOT", "BOTTOM", "TBT (BOT)", "TBT"
            GetSectionCWCount = 7
        Case "MID1", "MID 1", "MIDDLE 1"
            GetSectionCWCount = 6
        Case "MID2", "MID 2", "MIDDLE 2"
            GetSectionCWCount = 8
        Case "MID3", "MID 3", "MIDDLE 3"
            GetSectionCWCount = 9
        Case "MID4", "MID 4", "MIDDLE 4"
            GetSectionCWCount = 9
        Case "MID5", "MID 5", "MIDDLE 5"
            GetSectionCWCount = 9
        Case "MID6", "MID 6", "MIDDLE 6"
            GetSectionCWCount = 10
        Case "TOP"
            GetSectionCWCount = 13
        Case Else
            GetSectionCWCount = 0
            MsgBox "Unknown section type: " & sectionType, vbExclamation
    End Select
End Function

' ==================================================================================
' SECTION 4: LOAD SHEET CONFIGURATIONS
' ==================================================================================

Public Function LoadSheetConfigs(sectionType As String) As SheetConfig()
    Dim configString As String
    Dim configs() As SheetConfig

    Select Case UCase(Trim(sectionType))
        Case "BOT", "BOTTOM", "TBT (BOT)", "TBT"
            configString = BOT_GROUPS
        Case "MID1", "MID 1", "MIDDLE 1"
            configString = MID1_GROUPS
        Case "MID2", "MID 2", "MIDDLE 2"
            configString = MID2_GROUPS
        Case "MID3", "MID 3", "MIDDLE 3"
            configString = MID3_GROUPS
        Case "MID4", "MID 4", "MIDDLE 4"
            configString = MID4_GROUPS
        Case "MID5", "MID 5", "MIDDLE 5"
            configString = MID5_GROUPS
        Case "MID6", "MID 6", "MIDDLE 6"
            configString = MID6_GROUPS
        Case "TOP"
            configString = TOP_GROUPS
        Case Else
            MsgBox "Unknown section type: " & sectionType, vbExclamation
            ReDim configs(1 To 1)
            LoadSheetConfigs = configs
            Exit Function
    End Select

    configs = ParseConfigString(configString)
    LoadSheetConfigs = configs
End Function

' ==================================================================================
' SECTION 5: HELPER FUNCTIONS
' ==================================================================================

Private Function ParseConfigString(configString As String) As SheetConfig()
    Dim parts() As String
    Dim configs() As SheetConfig
    Dim i As Integer
    Dim subParts() As String

    parts = Split(configString, ",")
    ReDim configs(1 To UBound(parts) + 1)

    For i = 0 To UBound(parts)
        subParts = Split(Trim(parts(i)), "|")
        If UBound(subParts) = 2 Then
            configs(i + 1).sheetName = Trim(subParts(0))
            configs(i + 1).cwStart = CInt(subParts(1))
            configs(i + 1).cwEnd = CInt(subParts(2))
        End If
    Next i

    ParseConfigString = configs
End Function

Public Function CreateSheetConfig(sheetName As String, cwStart As Integer, cwEnd As Integer) As SheetConfig
    Dim config As SheetConfig
    config.sheetName = sheetName
    config.cwStart = cwStart
    config.cwEnd = cwEnd
    CreateSheetConfig = config
End Function

' ==================================================================================
' SECTION 6: NAMED RANGE MAPPING
' ==================================================================================
' Convert sheet name to named range name
' Sheet: "CW2-8" → Named Range: "MID4_CW2_8"
' ==================================================================================

Public Function BuildNamedRangeNameFixed(sectionType As String, sheetName As String) As String
    Dim sType As String, sName As String
    sType = UCase(Trim(sectionType))
    sName = UCase(Trim(sheetName))

    ' Chuẩn hóa section type
    Select Case sType
        Case "BOT", "BOTTOM", "TBT (BOT)", "TBT"
            sType = "BOT"
        Case "MID 1", "MIDDLE 1"
            sType = "MID1"
        Case "MID 2", "MIDDLE 2"
            sType = "MID2"
        Case "MID 3", "MIDDLE 3"
            sType = "MID3"
        Case "MID 4", "MIDDLE 4"
            sType = "MID4"
        Case "MID 5", "MIDDLE 5"
            sType = "MID5"
        Case "MID 6", "MIDDLE 6"
            sType = "MID6"
    End Select

    ' Đổi dash "-" thành underscore "_"
    sName = Replace(sName, "-", "_")

    ' Build named range: SECTIONTYPE_SHEETNAME
    BuildNamedRangeNameFixed = sType & "_" & sName

    Debug.Print "BuildNamedRangeNameFixed: " & sectionType & " + " & sheetName & " -> " & BuildNamedRangeNameFixed
End Function

' ==================================================================================
' HẾT FILE CẤU HÌNH
' ==================================================================================
