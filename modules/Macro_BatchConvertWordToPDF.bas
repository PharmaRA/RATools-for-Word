Attribute VB_Name = "Macro_BatchConvertWordToPDF"
Option Explicit

' ==========================================
' Word 批量转 PDF（含锁定域所见即所得、目录刷新与转换报告）
' 模式选择/文件选择/遍历改用 Mod_Core_* 公共层；
' 原 7 个模块级状态收敛为过程内会话上下文（ConvertSession）传参。
' 注意：本宏刻意以可见窗口打开文档导出（修复页眉页脚边框线丢失），
' 不使用公共层的后台打开函数。
' ==========================================

Private Const DIALOG_TITLE As String = "Word批量转PDF"

' 转换选项序号常量
Private Const CONVERT_OPT_WYSIWYG As String = "1"     ' 所见即所得（锁定全部域导出，推荐）
Private Const CONVERT_OPT_PAGE_ONLY As String = "2"   ' 仅刷新页码（保留目录格式）
Private Const CONVERT_OPT_FULL_TOC As String = "3"    ' 刷新整个目录（更新标题+页码）

' 会话上下文：一次批量转换的全部状态
Private Type ConvertSession
    fso As Object
    reportRows As Collection
    lastOutputPath As String
    cloudOutputFolder As String
    cloudOutputChosen As Boolean
    includeRevisionMarks As Boolean
    successCount As Long
    failCount As Long
    totalFileCount As Long
    processedFileCount As Long
    updateType As Long   ' 转换选项（1=所见即所得/锁定全部域，2=仅刷新页码，3=刷新整个目录）
End Type

' ==================== 主入口 ====================
Sub BatchConvertWordToPDF()
    Dim session As ConvertSession
    Dim modeInput As String
    Dim optionInput As String
    Dim folderPath As String
    Dim fileList As Collection
    Dim i As Long
    Dim reportPath As String
    Dim viewReport As VbMsgBoxResult
    Dim optionDesc As String

    ' 检查Word版本
    If Val(Application.Version) < 12 Then
        MsgBox "当前Word版本不支持PDF导出，请使用Word 2007及以上版本。", vbCritical, DIALOG_TITLE
        Exit Sub
    End If

    session.updateType = 1  ' 默认所见即所得（锁定全部域）
    Set session.fso = CreateObject("Scripting.FileSystemObject")

    ' 第一步：选择模式
    modeInput = ChooseBatchMode(DIALOG_TITLE)
    If modeInput = "" Then Exit Sub

    ' 第二步：选择转换选项（1=所见即所得，2=仅刷新页码，3=刷新整个目录）
    optionInput = ChooseConvertOption(DIALOG_TITLE, session.includeRevisionMarks)
    If optionInput = "" Then Exit Sub

    Select Case optionInput
    Case CONVERT_OPT_WYSIWYG
        session.updateType = 1
        optionDesc = "所见即所得（锁定全部域）"
    Case CONVERT_OPT_PAGE_ONLY
        session.updateType = 2
        optionDesc = "仅刷新页码"
    Case CONVERT_OPT_FULL_TOC
        session.updateType = 3
        optionDesc = "刷新整个目录"
    Case Else
        MsgBox "输入无效，请输入 1、2 或 3。", vbExclamation, DIALOG_TITLE
        Exit Sub
    End Select

    ' 第三步：按模式收集文件
    Select Case modeInput
    Case BATCH_MODE_CURRENT
        If Documents.Count = 0 Then
            MsgBox "当前没有打开的文档！", vbExclamation, DIALOG_TITLE
            Exit Sub
        End If

    Case BATCH_MODE_FILES
        Set fileList = PickWordFiles("请选择一个或多个Word文档")
        If fileList Is Nothing Then Exit Sub

    Case BATCH_MODE_FOLDER
        folderPath = PickFolder("请选择包含Word文档的文件夹")
        If folderPath = "" Then Exit Sub

        Set fileList = New Collection
        Application.StatusBar = "正在扫描文件..."
        CollectWordFiles folderPath, fileList

        If fileList.Count = 0 Then
            Application.StatusBar = False
            MsgBox "所选文件夹（含子文件夹）中未找到 Word 文档。", vbExclamation, DIALOG_TITLE
            Exit Sub
        End If

    Case Else
        MsgBox "输入无效，请输入 1、2 或 3。", vbExclamation, DIALOG_TITLE
        Exit Sub
    End Select

    BeginBatchUI suppressAlerts:=True
    On Error GoTo ErrorHandler

    ' 第四步：执行转换
    If modeInput = BATCH_MODE_CURRENT Then
        ConvertActiveDocument session
    Else
        session.totalFileCount = fileList.Count
        For i = 1 To fileList.Count
            ConvertOneFile session, CStr(fileList(i))
        Next i
    End If

    Application.ScreenUpdating = True

    ' 完成提示
    If modeInput = BATCH_MODE_CURRENT Then
        If session.successCount > 0 Or session.failCount > 0 Then
            MsgBox "当前文档处理完成：" & vbCrLf & _
                IIf(session.failCount > 0, "注意：转换失败。", "转换成功！PDF已保存到：" & vbCrLf & session.lastOutputPath), _
                vbInformation, DIALOG_TITLE
        End If
    Else
        viewReport = MsgBox("处理完成！" & vbCrLf & _
            "成功: " & session.successCount & " 个" & vbCrLf & _
            "失败: " & session.failCount & " 个" & vbCrLf & vbCrLf & _
            "是否保存 XLSX 处理报告？", vbYesNo + vbQuestion, DIALOG_TITLE)
        If viewReport = vbYes Then
            reportPath = SavePdfReport(session, optionDesc)
            If Len(reportPath) > 0 Then MsgBox "报告已保存到：" & vbCrLf & reportPath, vbInformation, DIALOG_TITLE
        End If
    End If

Cleanup:
    EndBatchUI
    Set session.fso = Nothing
    Exit Sub

ErrorHandler:
    MsgBox "处理过程出错: " & Err.Description, vbCritical, DIALOG_TITLE
    Resume Cleanup
End Sub

Private Function SavePdfReport(ByRef session As ConvertSession, ByVal optionDesc As String, _
                               Optional ByVal outputPath As String = "") As String
    SavePdfReport = SaveBatchXlsxReport("PDF转换报告", _
        "成功 " & session.successCount & "，失败 " & session.failCount & "。转换选项：" & optionDesc & _
        IIf(session.includeRevisionMarks, "；包含修订标记", "；不含修订标记"), _
        Array("文件名", "转换结果", "问题摘要", "源文件位置", "PDF 输出位置"), session.reportRows, outputPath)
End Function

' ==================== 转换选项选择对话框 ====================
Private Function ChooseConvertOption(ByVal dialogTitle As String, _
                                     Optional ByRef includeMarkup As Boolean = False) As String
    Dim dlg As Object
    Dim answer As VbMsgBoxResult

    includeMarkup = False
    On Error GoTo FallbackInputBox
    Set dlg = VBA.UserForms.Add("frmBatchMode")
    dlg.InitPdfOptions dialogTitle
    dlg.Show vbModal
    ChooseConvertOption = dlg.SelectedMode
    If Len(ChooseConvertOption) > 0 Then includeMarkup = dlg.IncludeRevisionMarks
    Unload dlg
    Exit Function

FallbackInputBox:
    On Error Resume Next
    If Not dlg Is Nothing Then Unload dlg
    On Error GoTo 0
    includeMarkup = False
    ChooseConvertOption = ChooseConvertOptionLegacy(dialogTitle)
    Select Case ChooseConvertOption
        Case CONVERT_OPT_WYSIWYG, CONVERT_OPT_PAGE_ONLY, CONVERT_OPT_FULL_TOC
            answer = MsgBox("导出时包含修订标记？" & vbCrLf & "标记可能包含批注，不接受或拒绝源文档修订。", _
                            vbYesNoCancel + vbQuestion + vbDefaultButton2, dialogTitle)
            If answer = vbCancel Then ChooseConvertOption = vbNullString
            includeMarkup = (answer = vbYes)
    End Select
End Function

' 与范围选择保持一致：仅导入宏、缺少窗体时使用原生输入框。
Private Function ChooseConvertOptionLegacy(ByVal dialogTitle As String) As String
    Dim answer As String

    answer = InputBox("请输入 PDF 转换选项序号：" & vbCrLf & vbCrLf & _
                      "1 - 所见即所得（推荐）：锁定全部域导出，绝对不刷新任何目录/编号/交叉引用，导出后自动恢复" & vbCrLf & _
                      "2 - 仅刷新页码：仅更新目录页码，保留目录排版与文本" & vbCrLf & _
                      "3 - 刷新整个目录：更新目录全部标题与页码", _
                      dialogTitle, CONVERT_OPT_WYSIWYG)

    If StrPtr(answer) = 0 Then
        ChooseConvertOptionLegacy = ""
    Else
        ChooseConvertOptionLegacy = Trim$(answer)
    End If
End Function

' Resolve cloud folders before handing paths to FileSystemObject.
Private Function BuildPdfOutputPath(ByRef session As ConvertSession, _
                                    ByVal sourceFolder As String, _
                                    ByVal documentName As String) As String
    Dim outputFolder As String

    outputFolder = sourceFolder
    If IsWebPath(outputFolder) Then
        outputFolder = ResolveWebPathToLocalFolder(outputFolder)
        If Len(outputFolder) = 0 Then
            If Not session.cloudOutputChosen Then
                session.cloudOutputChosen = True
                session.cloudOutputFolder = PickFolder("未找到云端文件的本地同步位置，请选择 PDF 保存文件夹")
            End If
            outputFolder = session.cloudOutputFolder
        End If
    End If

    If Len(outputFolder) = 0 Then
        Err.Raise vbObjectError + 2401, , "已取消选择 PDF 保存文件夹。"
    End If
    If IsWebPath(outputFolder) Then
        Err.Raise vbObjectError + 2402, , "PDF 需要保存到本地或已同步的文件夹，请勿选择网页地址。"
    End If
    If Not session.fso.FolderExists(outputFolder) Then
        Err.Raise vbObjectError + 2403, , "PDF 保存文件夹不存在或无法访问。"
    End If

    BuildPdfOutputPath = session.fso.BuildPath(outputFolder, _
        session.fso.GetBaseName(documentName) & ".pdf")
End Function

' ==================== 处理当前活动文档 ====================
Private Sub ConvertActiveDocument(ByRef session As ConvertSession)
    Dim doc As Document
    Dim pdfFileName As String
    Dim fieldStates As Collection
    Dim exportErrorNumber As Long
    Dim exportErrorDescription As String

    Set doc = ActiveDocument
    On Error GoTo ActiveDocError

    If doc.Path = "" Then
        MsgBox "请先保存当前文档，以便确定PDF输出位置。", vbExclamation, DIALOG_TITLE
        Exit Sub
    End If

    pdfFileName = BuildPdfOutputPath(session, doc.Path, doc.Name)

    Application.StatusBar = "正在处理: " & doc.Name
    DoEvents

    ' 根据选项执行转换前处理
    If session.updateType = 1 Then
        ' 所见即所得：锁定全部域
        Set fieldStates = CaptureFieldLockStates(doc)
        LockCapturedFields fieldStates
    ElseIf session.updateType = 2 Then
        ' 仅刷新页码
        RefreshTableOfContents doc, 2
    ElseIf session.updateType = 3 Then
        ' 刷新整个目录
        RefreshTableOfContents doc, 1
    End If

    SafeExportAsPDF doc, pdfFileName, session.includeRevisionMarks

    If Not RestoreFieldLockStates(fieldStates) Then
        Err.Raise vbObjectError + 2301, , "PDF 已导出，但部分域的原始锁定状态无法恢复，请检查文档。"
    End If
    Set fieldStates = Nothing

    session.successCount = session.successCount + 1
    session.lastOutputPath = pdfFileName
    Exit Sub

ActiveDocError:
    exportErrorNumber = Err.Number
    exportErrorDescription = GetFriendlyErrorMessage(exportErrorNumber, Err.Description)
    If Not RestoreFieldLockStates(fieldStates) Then
        exportErrorDescription = exportErrorDescription & vbCrLf & "部分域的原始锁定状态无法恢复，请检查文档。"
    End If
    Application.ScreenUpdating = False
    session.failCount = session.failCount + 1
    MsgBox "转换失败：" & exportErrorDescription, vbCritical, DIALOG_TITLE
End Sub

' ==================== 处理单个文件 ====================
Private Sub ConvertOneFile(ByRef session As ConvertSession, ByVal filePath As String)
    Dim doc As Document
    Dim pdfFileName As String
    Dim fileName As String
    Dim wasAlreadyOpen As Boolean
    Dim publishedPath As String
    Dim fieldStates As Collection
    Dim exportErrorDescription As String

    fileName = "云端文档"

    On Error GoTo FileError
    If session.reportRows Is Nothing Then Set session.reportRows = New Collection
    If Not IsWebPath(filePath) Then fileName = session.fso.GetFileName(filePath)

    session.processedFileCount = session.processedFileCount + 1
    ShowBatchProgress session.processedFileCount, session.totalFileCount, fileName
    DoEvents

    ' 刻意以可见窗口打开：不可见窗口导出会丢失页眉/页脚中的边框线
    On Error Resume Next
    Set doc = Documents(filePath)
    On Error GoTo FileError
    wasAlreadyOpen = Not doc Is Nothing
    If Not wasAlreadyOpen Then
        Set doc = Documents.Open(FileName:=filePath, Visible:=True, ReadOnly:=True, AddToRecentFiles:=False)
    End If

    If Not wasAlreadyOpen Then doc.ActiveWindow.Visible = True
    If doc.ActiveWindow.View.Type <> wdPrintView Then
        doc.ActiveWindow.View.Type = wdPrintView
    End If

    fileName = doc.Name
    If IsWebPath(filePath) Then
        pdfFileName = BuildPdfOutputPath(session, doc.Path, doc.Name)
    Else
        ' Prefer the selected local path even when Word reports a cloud URL.
        pdfFileName = BuildPdfOutputPath(session, session.fso.GetParentFolderName(filePath), _
            session.fso.GetFileName(filePath))
    End If

    ' 根据选项执行转换前处理
    If session.updateType = 1 Then
        ' 所见即所得：锁定全部域
        If wasAlreadyOpen Then Set fieldStates = CaptureFieldLockStates(doc)
        SetAllFieldsLocked doc, True
    ElseIf session.updateType = 2 Then
        ' 仅刷新页码
        RefreshTableOfContents doc, 2
    ElseIf session.updateType = 3 Then
        ' 刷新整个目录
        RefreshTableOfContents doc, 1
    End If

    SafeExportAsPDF doc, pdfFileName, session.includeRevisionMarks

    publishedPath = pdfFileName
    If wasAlreadyOpen Then
        If Not RestoreFieldLockStates(fieldStates) Then
            Err.Raise vbObjectError + 2301, , "PDF 已导出，但部分域的原始锁定状态无法恢复，请检查文档。"
        End If
        Set fieldStates = Nothing
    Else
        doc.Close SaveChanges:=wdDoNotSaveChanges
    End If

    session.successCount = session.successCount + 1
    session.lastOutputPath = pdfFileName
    session.reportRows.Add Array(fileName, "成功", "", filePath, publishedPath)
    GoTo Finally

FileError:
    exportErrorDescription = GetFriendlyErrorMessage(Err.Number, Err.Description)
    If wasAlreadyOpen Then
        If Not RestoreFieldLockStates(fieldStates) Then
            exportErrorDescription = exportErrorDescription & vbCrLf & "部分域的原始锁定状态无法恢复，请检查文档。"
        End If
    ElseIf Not doc Is Nothing Then
        On Error Resume Next
        doc.Close SaveChanges:=wdDoNotSaveChanges
        On Error GoTo 0
    End If
    Application.ScreenUpdating = False
    session.failCount = session.failCount + 1
    session.reportRows.Add Array(fileName, "失败", exportErrorDescription, filePath, publishedPath)

Finally:
    Set doc = Nothing
    DoEvents
End Sub

Private Sub RememberFieldLock(ByVal states As Collection, ByVal fld As Field)
    Dim state As New Collection
    state.Add fld
    state.Add CBool(fld.Locked)
    states.Add state
End Sub

Private Function CaptureFieldLockStates(ByVal doc As Document) As Collection
    Dim states As New Collection
    Dim story As Range
    Dim fld As Field
    Dim shape As Shape
    Dim text As Range
    ' Capture the entire snapshot before locking, including duplicate exposures
    ' through StoryRanges and Shapes: every snapshot then has the original value.
    For Each story In doc.StoryRanges
        Do
            For Each fld In story.Fields
                RememberFieldLock states, fld
            Next fld
            Set story = story.NextStoryRange
        Loop While Not story Is Nothing
    Next story
    For Each shape In doc.Shapes
        Set text = Nothing
        On Error Resume Next
        Set text = shape.TextFrame.TextRange
        On Error GoTo 0
        If Not text Is Nothing Then
            For Each fld In text.Fields
                RememberFieldLock states, fld
            Next fld
        End If
    Next shape
    Set CaptureFieldLockStates = states
End Function

Private Sub LockCapturedFields(ByVal states As Collection)
    Dim state As Collection
    Dim fld As Field
    For Each state In states
        Set fld = state(1)
        fld.Locked = True
    Next state
End Sub

Private Function RestoreFieldLockStates(ByVal states As Collection) As Boolean
    Dim state As Collection
    Dim fld As Field
    RestoreFieldLockStates = True
    If states Is Nothing Then Exit Function
    On Error Resume Next
    For Each state In states
        Err.Clear
        Set fld = state(1)
        fld.Locked = CBool(state(2))
        If Err.Number <> 0 Then RestoreFieldLockStates = False
    Next state
    Err.Clear
    On Error GoTo 0
End Function

' ==================== 辅助函数：批量锁定/解锁全部域 ====================
Public Sub SetAllFieldsLocked(doc As Document, ByVal lockState As Boolean)
    Dim storyRange As Range
    Dim fld As Field
    Dim shp As Shape

    On Error Resume Next
    ' 1. 遍历全部故事区（正文、页眉、页脚、脚注、尾注、文本框等）
    For Each storyRange In doc.StoryRanges
        Do
            storyRange.Fields.Locked = lockState
            For Each fld In storyRange.Fields
                fld.Locked = lockState
            Next fld
            Set storyRange = storyRange.NextStoryRange
        Loop While Not (storyRange Is Nothing)
    Next storyRange

    ' 2. 补充遍历主文档形状内的文本框域（防遗漏）
    For Each shp In doc.Shapes
        If shp.TextFrame.HasText <> 0 Then
            shp.TextFrame.TextRange.Fields.Locked = lockState
            For Each fld In shp.TextFrame.TextRange.Fields
                fld.Locked = lockState
            Next fld
        End If
    Next shp
    On Error GoTo 0
End Sub

' ==================== 辅助函数：刷新目录 ====================
Private Sub RefreshTableOfContents(doc As Document, ByVal uType As Long)
    Dim toc As TableOfContents
    Dim tof As TableOfFigures

    If uType = 1 Then
        ' 刷新整个目录（标题+页码）
        If doc.TablesOfContents.Count > 0 Then
            For Each toc In doc.TablesOfContents
                toc.Update
            Next toc
        End If
        If doc.TablesOfFigures.Count > 0 Then
            For Each tof In doc.TablesOfFigures
                tof.Update
            Next tof
        End If
    ElseIf uType = 2 Then
        ' 仅刷新页码
        If doc.TablesOfContents.Count > 0 Then
            For Each toc In doc.TablesOfContents
                toc.UpdatePageNumbers
            Next toc
        End If
        If doc.TablesOfFigures.Count > 0 Then
            For Each tof In doc.TablesOfFigures
                tof.UpdatePageNumbers
            Next tof
        End If
    End If
End Sub

' ==================== 辅助函数：安全导出PDF ====================
Private Function AvailablePdfPath(ByVal fso As Object, ByVal preferredPath As String) As String
    Dim candidate As String
    Dim suffix As Long
    candidate = preferredPath
    Do While fso.FileExists(candidate) Or fso.FolderExists(candidate)
        suffix = suffix + 1
        candidate = fso.BuildPath(fso.GetParentFolderName(preferredPath), _
                    fso.GetBaseName(preferredPath) & "_" & CStr(suffix) & ".pdf")
    Loop
    AvailablePdfPath = candidate
End Function

Private Sub SafeExportAsPDF(doc As Document, ByRef pdfFileName As String, _
                            Optional ByVal includeMarkup As Boolean = False)
    Dim fso As Object
    Dim reservation As Object
    Dim tempPdf As String
    Dim preferredPath As String
    Dim ownsTemp As Boolean
    Dim attempt As Long
    Dim moveError As Long
    Dim moveDescription As String
    Dim errorNumber As Long
    Dim errorDescription As String
    Dim shell As Object
    Dim exportItem As WdExportItem

    On Error GoTo Failed
    Set fso = CreateObject("Scripting.FileSystemObject")
    preferredPath = pdfFileName
    tempPdf = fso.BuildPath(fso.GetParentFolderName(preferredPath), fso.GetTempName & ".pdf")
    ' Reserve a unique file without overwriting any pre-existing path.
    Set reservation = fso.CreateTextFile(tempPdf, False)
    ownsTemp = True
    reservation.Close
    Set reservation = Nothing

    If doc.ActiveWindow.View.Type <> wdPrintView Then doc.ActiveWindow.View.Type = wdPrintView
    doc.Repaginate
    Application.ScreenUpdating = True
    DoEvents
    exportItem = wdExportDocumentContent
    If includeMarkup Then exportItem = wdExportDocumentWithMarkup
    doc.ExportAsFixedFormat _
        OutputFileName:=tempPdf, _
        ExportFormat:=wdExportFormatPDF, _
        OpenAfterExport:=False, _
        OptimizeFor:=wdExportOptimizeForPrint, _
        Item:=exportItem, _
        CreateBookmarks:=wdExportCreateHeadingBookmarks, _
        DocStructureTags:=True

    For attempt = 1 To 1000
        pdfFileName = AvailablePdfPath(fso, preferredPath)
        On Error Resume Next
        Err.Clear
        fso.MoveFile tempPdf, pdfFileName
        moveError = Err.Number
        moveDescription = Err.Description
        On Error GoTo Failed
        If moveError = 0 Then
            ownsTemp = False
            Application.ScreenUpdating = False
            Exit Sub
        End If
        ' Another writer may have claimed the name after selection; never replace it.
        If Not fso.FileExists(pdfFileName) And Not fso.FolderExists(pdfFileName) Then
            Err.Raise moveError, , moveDescription
        End If
    Next attempt
    Err.Raise vbObjectError + 2201, , "无法获得可用的 PDF 输出文件名。"
Failed:
    errorNumber = Err.Number
    errorDescription = Err.Description
    On Error Resume Next
    If Not reservation Is Nothing Then reservation.Close
    If ownsTemp Then
        Set shell = CreateObject("Shell.Application")
        shell.Namespace(10).MoveHere tempPdf, 4 Or 16 Or 1024
        If fso.FileExists(tempPdf) Then errorDescription = errorDescription & vbCrLf & "临时文件可能保留在：" & tempPdf
    End If
    Application.ScreenUpdating = False
    On Error GoTo 0
    Err.Raise errorNumber, , errorDescription
End Sub

' ==================== 辅助函数：友好的错误提示 ====================
Private Function GetFriendlyErrorMessage(ByVal errNumber As Long, ByVal errDesc As String) As String
    Select Case errNumber
    Case 5124
        GetFriendlyErrorMessage = "文件被锁定或被占用，无法打开"
    Case 5174
        GetFriendlyErrorMessage = "文件不存在或路径无效"
    Case 5152
        GetFriendlyErrorMessage = "文件名损坏，无法打开"
    Case 6148
        GetFriendlyErrorMessage = "文档结构异常，无法完成操作"
    Case Else
        Dim msg As String
        msg = errDesc
        If InStr(msg, "being used") > 0 Or InStr(msg, "locked") > 0 Then
            GetFriendlyErrorMessage = "文件被锁定或被占用，无法打开"
        ElseIf InStr(msg, "could not be opened") > 0 Then
            GetFriendlyErrorMessage = "文件不存在或无法打开"
        ElseIf InStr(msg, "password") > 0 Then
            GetFriendlyErrorMessage = "文档已加密，需要密码才能打开"
        ElseIf InStr(msg, "read-only") > 0 Then
            GetFriendlyErrorMessage = "文档为只读状态，可能被保护或被占用"
        Else
            GetFriendlyErrorMessage = msg
        End If
    End Select
End Function
