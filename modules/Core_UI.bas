Attribute VB_Name = "Core_UI"
Option Explicit

' =============================================
' 公共层：批处理交互（模式选择/文件选择/进度）
' =============================================

' 三模式取值约定
Public Const BATCH_MODE_CURRENT As String = "1"
Public Const BATCH_MODE_FILES As String = "2"
Public Const BATCH_MODE_FOLDER As String = "3"

' 统一的三模式选择对话框；返回 "1"/"2"/"3"，用户取消返回空串。
' 优先弹出卡片选择窗体 frmBatchMode；在仅导入 Core_UI 的孤立测试环境回退至 InputBox。
Public Function ChooseBatchMode(ByVal dialogTitle As String) As String
    Dim dlg As Object

    On Error GoTo FallbackInputBox
    Set dlg = VBA.UserForms.Add("frmBatchMode")
    dlg.InitDialog dialogTitle, BATCH_MODE_CURRENT
    dlg.Show vbModal
    ChooseBatchMode = dlg.SelectedMode
    Unload dlg
    Exit Function

FallbackInputBox:
    On Error Resume Next
    If Not dlg Is Nothing Then Unload dlg
    On Error GoTo 0
    ChooseBatchMode = ChooseBatchModeLegacy(dialogTitle)
End Function

' 使用 StrPtr 区分「点了取消」与「清空后确定」，两者都视为取消。
Private Function ChooseBatchModeLegacy(ByVal dialogTitle As String) As String
    Dim answer As String

    answer = InputBox("请输入处理模式序号：" & vbCrLf & vbCrLf & _
                      "1 - 仅当前文档：处理当前打开的文档" & vbCrLf & _
                      "2 - 多文件模式：选择单个或多个文件" & vbCrLf & _
                      "3 - 文件夹模式：递归处理所选文件夹内全部 Word 文档", _
                      dialogTitle, BATCH_MODE_CURRENT)

    If StrPtr(answer) = 0 Then
        ChooseBatchModeLegacy = ""
    Else
        ChooseBatchModeLegacy = Trim$(answer)
    End If
End Function

' Word 文档多选对话框；返回所选路径集合，用户取消返回 Nothing
Public Function PickWordFiles(ByVal dialogTitle As String) As Collection
    Dim result As Collection
    Dim i As Long

    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = dialogTitle
        .AllowMultiSelect = True
        .Filters.Clear
        .Filters.Add "Word 文档", "*.doc; *.docx; *.docm", 1
        If .Show = -1 Then
            Set result = New Collection
            For i = 1 To .SelectedItems.count
                result.Add .SelectedItems(i)
            Next i
        End If
    End With

    Set PickWordFiles = result
End Function

' 文件夹选择对话框；用户取消返回空串
Public Function PickFolder(ByVal dialogTitle As String) As String
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = dialogTitle
        If .Show = -1 Then PickFolder = .SelectedItems(1)
    End With
End Function

' 状态栏进度显示
Public Sub ShowBatchProgress(ByVal currentIndex As Long, _
                             ByVal totalCount As Long, _
                             ByVal itemLabel As String)
    Application.StatusBar = "正在处理 [" & currentIndex & "/" & totalCount & "] " & itemLabel
End Sub

Public Function SaveBatchXlsxReport(ByVal reportTitle As String, ByVal summary As String, _
                                    ByVal headings As Variant, ByVal rows As Collection, _
                                    Optional ByVal outputPath As String = "") As String
    Const xlWBATWorksheet As Long = -4167
    Const xlOpenXMLWorkbook As Long = 51
    Dim excelApp As Object, workbook As Object, sheet As Object, details As Object
    Dim selected As Variant, entry As Variant, values() As Variant
    Dim columnCount As Long, rowIndex As Long, columnIndex As Long
    Dim failure As String

    On Error GoTo Failed
    Set excelApp = CreateObject("Excel.Application")
    If Len(outputPath) = 0 Then
        excelApp.Visible = True
        selected = excelApp.GetSaveAsFilename(reportTitle & "_" & Format$(Now, "yyyymmdd_hhnnss") & ".xlsx", _
            "Excel 工作簿 (*.xlsx),*.xlsx", 1, "保存" & reportTitle)
        If VarType(selected) = vbBoolean Then GoTo Finish
        outputPath = CStr(selected)
        If LCase$(Right$(outputPath, 5)) <> ".xlsx" Then outputPath = outputPath & ".xlsx"
    End If

    Set workbook = excelApp.Workbooks.Add(xlWBATWorksheet)
    Set sheet = workbook.Worksheets(1)
    sheet.Name = reportTitle
    columnCount = UBound(headings) + 1
    ReDim values(1 To rows.Count + 1, 1 To columnCount)
    rowIndex = 1
    For columnIndex = 1 To columnCount
        values(1, columnIndex) = headings(columnIndex - 1)
    Next columnIndex
    For Each entry In rows
        rowIndex = rowIndex + 1
        For columnIndex = 1 To columnCount
            values(rowIndex, columnIndex) = entry(columnIndex - 1)
        Next columnIndex
    Next entry

    sheet.Range("A1").Resize(1, columnCount).Merge
    sheet.Range("A1").Value2 = summary
    sheet.Range("A2").Value2 = "报告时间 " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    Set details = sheet.Range("A3").Resize(rowIndex, columnCount)
    details.NumberFormat = "@"
    details.Value2 = values
    details.Rows(1).Font.Bold = True
    details.AutoFilter
    details.ColumnWidth = 60
    details.Columns(1).ColumnWidth = 32
    details.Columns(2).ColumnWidth = 16
    details.Columns(3).ColumnWidth = 44
    details.WrapText = True
    details.Rows.AutoFit
    workbook.SaveAs outputPath, xlOpenXMLWorkbook
    SaveBatchXlsxReport = outputPath
Finish:
    On Error Resume Next
    If Not workbook Is Nothing Then workbook.Close False
    If Not excelApp Is Nothing Then excelApp.Quit
    On Error GoTo 0
    If Len(failure) > 0 Then Err.Raise vbObjectError + 1, reportTitle, failure
    Exit Function
Failed:
    failure = "保存 XLSX 报告失败：" & Err.Description
    If excelApp Is Nothing Then failure = "无法启动 Microsoft Excel，请确认已安装桌面版 Excel。"
    Resume Finish
End Function
