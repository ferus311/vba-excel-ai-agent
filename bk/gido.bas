' ============================================================
'  TOOL: open_file
'  Mở file Excel bằng chính ứng dụng Excel hiện tại
' ============================================================
Public Function Tool_OpenFile(ByVal filePath As String) As String
    On Error GoTo EH

    filePath = Trim$(filePath)
    ' Vẫn giữ lại chốt chặn xử lý lỗi dấu Yen Nhật
    filePath = Replace(filePath, "¥", "\")
    filePath = Replace(filePath, "￥", "\")

    If Len(filePath) = 0 Then
        Tool_OpenFile = "[ERROR] open_file: đường dẫn không được để trống."
        Exit Function
    End If

    ' Kiểm tra xem file có tồn tại trên ổ cứng không
    If Len(Dir$(filePath)) = 0 Then
        Tool_OpenFile = "[ERROR] open_file: không tìm thấy file tại " & filePath
        Exit Function
    End If

    ' Tận dụng hàm FindOpenWB đã có sẵn trong MOD_Tools để kiểm tra xem file đã mở chưa
    Dim wb As Workbook
    Set wb = FindOpenWB(filePath)

    If Not wb Is Nothing Then
        ' Nếu file đã mở sẵn rồi, chỉ cần bật nó lên màn hình
        wb.Activate
        Tool_OpenFile = "Thành công: File đã được mở sẵn từ trước và vừa được kích hoạt hiển thị (" & wb.Name & ")."
        Exit Function
    End If

    ' Nếu chưa mở, tiến hành mở file bằng hàm chuẩn của Excel
    Set wb = Application.Workbooks.Open(filePath)
    wb.Activate

    Tool_OpenFile = "Thành công: Đã mở file Excel (" & wb.Name & ")."
    Exit Function

EH:
    Tool_OpenFile = "[ERROR] open_file: " & Err.Description
End Function

Case "open_file"
            Tool_Dispatch = Tool_OpenFile(XmlAttr(actionXml, "path"))

"  open_file     path=""..."" (Opens any file with default app)" & vbCrLf & _
