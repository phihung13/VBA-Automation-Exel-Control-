
' ==================================================================================
' MODULE: SectionTypeConfiguration
' MÔ TẢ: Cấu hình Section Type và CW Grouping cho dự án
' HƯ��NG DẪN: Chỉnh sửa các constant và array bên dưới theo yêu cầu dự án
' ==================================================================================

Option Explicit

' ==================================================================================
' SECTION 1: ĐỊNH NGHĨA SECTION TYPES
' ==================================================================================

' Danh sách tất cả các loại Section Type được hỗ trợ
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
' Định nghĩa nhóm CW cho từng Section Type
' Format: "SheetName|CWStart|CWEnd"
' Ví dụ: "CW1|1|1" = Sheet tên "CW1", chứa CW từ 1 đến 1
'        "CW3-4|3|4" = Sheet tên "CW3-4", chứa CW từ 3 đến 4
' ==================================================================================

' --- BOT (Bottom) ---
Private Const BOT_GROUPS As String = _
    "CW1|1|1," & _
    "CW2|2|2," & _
    "CW3|3|3," & _
    "CW4|4|4," & _
    "CW5|5|5," & _
    "CW6|6|6"

' --- MID1 (Middle 1) ---
Private Const MID1_GROUPS As String = _
    "CW1|1|1," & _
    "CW2|2|2," & _
    "CW3-4|3|4," & _
    "CW5-6|5|6," & _
    "CW7|7|7"

' --- MID2 (Middle 2) ---
Private Const MID2_GROUPS As String = _
    "CW1|1|1," & _
    "CW2|2|2," & _
    "CW3-6|3|6," & _
    "CW7|7|7"

' --- MID3 (Middle 3) ---
Private Const MID3_GROUPS As String = _
    "CW1|1|1," & _
    "CW2|2|2," & _
    "CW3-4|3|4," & _
    "CW5-8|5|8," & _
    "CW9|9|9"

' --- MID4 (Middle 4) ---
Private Const MID4_GROUPS As String = _
    "CW1|1|1," & _
    "CW2|2|2," & _
    "CW3-4|3|4," & _
    "CW5-8|5|8," & _
    "CW9|9|9"

' --- MID5 (Middle 5) ---
Private Const MID5_GROUPS As String = _
    "CW1|1|1," & _
    "CW2-3|2|3," & _
    "CW4-7|4|7," & _
    "CW8-9|8|9," & _
    "CW10-11|10|11," & _
    "CW12|12|12"

' --- MID6 (Middle 6) ---
Private Const MID6_GROUPS As String = _
    "CW1|1|1," & _
    "CW2-3|2|3," & _
    "CW4-7|4|7," & _
    "CW8-9|8|9," & _
    "CW10-11|10|11," & _
    "CW12|12|12"

' --- TOP ---
Private Const TOP_GROUPS As String = _
    "CW1|1|1," & _
    "CW2-3|2|3," & _
    "CW4-7|4|7," & _
    "CW8-10|8|10," & _
    "CW11|11|11," & _
    "CW12-13|12|13," & _
    "CW14|14|14"

' ==================================================================================
' SECTION 3: TOTAL CW COUNT PER SECTION TYPE
' ==================================================================================
' Số lượng CW tối đa của mỗi Section Type
' ==================================================================================

Public Function GetSectionCWCount(sectionType As String) As Integer
    Select Case UCase(Trim(sectionType))
        Case "BOT", "BOTTOM", "TBT (BOT)", "TBT"
            GetSectionCWCount = 6
        Case "MID1", "MID 1", "MIDDLE 1"
            GetSectionCWCount = 7
        Case "MID2", "MID 2", "MIDDLE 2"
            GetSectionCWCount = 7
        Case "MID3", "MID 3", "MIDDLE 3"
            GetSectionCWCount = 9
        Case "MID4", "MID 4", "MIDDLE 4"
            GetSectionCWCount = 9
        Case "MID5", "MID 5", "MIDDLE 5"
            GetSectionCWCount = 12
        Case "MID6", "MID 6", "MIDDLE 6"
            GetSectionCWCount = 12
        Case "TOP"
            GetSectionCWCount = 14
        Case Else
            GetSectionCWCount = 0
            MsgBox "Unknown section type: " & sectionType, vbExclamation
    End Select
End Function

' ==================================================================================
' SECTION 4: LOAD SHEET CONFIGURATIONS
' ==================================================================================
' Hàm chính để load cấu hình SheetConfig từ constants đã định nghĩa
' ==================================================================================

Public Function LoadSheetConfigs(sectionType As String) As SheetConfig()
    Dim configString As String
    Dim configs() As SheetConfig

    ' Lấy config string theo Section Type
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

    ' Parse config string thành array SheetConfig
    configs = ParseConfigString(configString)
    LoadSheetConfigs = configs
End Function

' ==================================================================================
' SECTION 5: HELPER FUNCTIONS
' ==================================================================================

' Parse config string thành SheetConfig array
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

' Tạo một SheetConfig object (giữ lại để tương thích ngược)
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
' Map Section Type + Sheet Name -> Named Range trong Excel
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

    ' Build named range name
    BuildNamedRangeNameFixed = sType & "_" & sName

    Debug.Print "BuildNamedRangeNameFixed: " & sectionType & " + " & sheetName & " -> " & BuildNamedRangeNameFixed
End Function

' ==================================================================================
' HẾT FILE CẤU HÌNH
' ==================================================================================
