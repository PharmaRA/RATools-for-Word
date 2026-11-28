Attribute VB_Name = "Macro_BatchDetectHighlights"
Option Explicit

' ==========================================
' 宏名称：BatchDetectHighlights
' 功能：批量检测文档是否包含高亮（突出显示颜色）
' ==========================================

Private Const DIALOG_TITLE As String = "批量检测高亮内容"

Sub BatchDetectHighlights()
    Dim userChoice As String
    Dim targetFiles As Collection
    Dim reportRows As New Collection
    Dim reportChoice As VbMsgBoxResult
    Dim reportPath As String, summary As String
    Dim filePath As Variant, entry As Variant
    Dim hitCount As Long, clearCount As Long, errorCount As Long
    Dim folderPath As String
    Dim startTime As Double
    Dim firstHighlight As Range
    Dim detectionError As String

    userChoice = ChooseBatchMode(DIALOG_TITLE)
    If userChoice = "" Then Exit Sub

    Set targetFiles = New Collection

    Select Case userChoice
        Case BATCH_MODE_CURRENT
            If Documents.count = 0 Then
                MsgBox "当前没有打开的文档！", vbExclamation, DIALOG_TITLE
                Exit Sub
            End If

            If TryFindFirstHighlight(ActiveDocument, firstHighlight, detectionError) Then
                If MsgBox("当前文档：发现有突出显示颜色！是否跳转到第一处？", _
                          vbQuestion + vbYesNo, DIALOG_TITLE) = vbYes Then
                    ActiveDocument.Activate
                    firstHighlight.Select
                    ActiveWindow.ScrollIntoView firstHighlight, True
                End If
            ElseIf Len(detectionError) > 0 Then
                MsgBox "检测失败：" & detectionError, vbExclamation, DIALOG_TITLE
            Else
                MsgBox "当前文档：不包含突出显示颜色。", vbInformation, DIALOG_TITLE
            End If
            Exit Sub

        Case BATCH_MODE_FILES
            Set targetFiles = PickWordFiles("请选择要检测的 Word 文件")
            If targetFiles Is Nothing Then Exit Sub

        Case BATCH_MODE_FOLDER
            folderPath = PickFolder("请选择包含 Word 文件的文件夹")
            If folderPath = "" Then Exit Sub
            Application.StatusBar = "正在扫描文件..."
            CollectWordFiles folderPath, targetFiles

        Case Else
            MsgBox "输入无效，请输入 1、2 或 3。", vbExclamation, DIALOG_TITLE
            Exit Sub
    End Select

    If targetFiles.count = 0 Then
        Application.StatusBar = False
        MsgBox "未找到需要处理的文件！", vbExclamation, DIALOG_TITLE
        Exit Sub
    End If

    reportChoice = MsgBox("选择批量检测报告格式：" & vbCrLf & _
        "是：XLSX，可按检测结果筛选（默认）" & vbCrLf & _
        "否：Word，可双击跳转到第一处高亮", vbYesNoCancel + vbQuestion, DIALOG_TITLE)
    If reportChoice = vbCancel Then
        Application.StatusBar = False
        Exit Sub
    End If

    BeginBatchUI
    On Error GoTo ErrH
    startTime = Timer

    For Each filePath In targetFiles
        ShowBatchProgress reportRows.Count + 1, targetFiles.Count, CStr(filePath)
        entry = InspectHighlightFile(CStr(filePath))
        reportRows.Add entry
        Select Case entry(1)
            Case "包含高亮": hitCount = hitCount + 1
            Case "无": clearCount = clearCount + 1
            Case Else: errorCount = errorCount + 1
        End Select
    Next filePath
    EndBatchUI
    On Error GoTo ReportError

    summary = "共 " & reportRows.Count & " 个文件，包含高亮 " & hitCount & _
        "，无高亮 " & clearCount & "，未能检测 " & errorCount
    If reportChoice = vbYes Then
        reportPath = SaveBatchXlsxReport("高亮检测报告", summary, _
            Array("文件名", "检测结果", "命中摘要或错误原因", "文件位置"), reportRows)
        If Len(reportPath) = 0 Then Exit Sub
        MsgBox summary & vbCrLf & "报告已保存到：" & vbCrLf & reportPath, vbInformation, DIALOG_TITLE
    Else
        ShowHighlightWordReport reportRows
        MsgBox "检测完成！共扫描 " & targetFiles.Count & " 个文件。" & vbCrLf & _
            "耗时 " & Format(Timer - startTime, "0.00") & " 秒。", vbInformation, DIALOG_TITLE
    End If
    Exit Sub

ErrH:
    EndBatchUI
    MsgBox "检测过程出错：" & Err.Description, vbCritical, DIALOG_TITLE
    Exit Sub
ReportError:
    MsgBox Err.Description, vbExclamation, DIALOG_TITLE
End Sub

Private Function InspectHighlightFile(ByVal filePath As String) As Variant
    Dim doc As Document, hit As Range
    Dim wasAlreadyOpen As Boolean
    Dim status As String, reason As String, closeError As String

    On Error GoTo Failed
    Set doc = SafeOpenDocument(filePath, True, wasAlreadyOpen, reason)
    If doc Is Nothing Or Len(reason) > 0 Then
        status = "无法打开文件"
        If Len(reason) = 0 Then reason = "Word 未能打开文件。"
    ElseIf TryFindFirstHighlight(doc, hit, reason) Then
        status = "包含高亮"
        reason = GetHighlightSummary(hit)
    ElseIf Len(reason) > 0 Then
        status = "检测失败"
    Else
        status = "无"
        reason = "--"
    End If
Finish:
    If Not wasAlreadyOpen And Not doc Is Nothing Then
        If Not CloseDocumentQuietly(doc, False, closeError) Then
            status = "检测失败"
            reason = reason & " 关闭失败：" & closeError
        End If
    End If
    InspectHighlightFile = Array(Mid$(filePath, InStrRev(Replace(filePath, "/", "\"), "\") + 1), _
        status, reason, filePath)
    Exit Function
Failed:
    status = "检测失败"
    reason = Err.Description
    Resume Finish
End Function

Private Sub ShowHighlightWordReport(ByVal reportRows As Collection)
    Dim reportDoc As Document, tbl As Table, buttonRange As Range
    Dim entry As Variant, rowIndex As Long
    Set reportDoc = Documents.Add
    With reportDoc.Content
        .InsertAfter "突出显示颜色检测报告" & vbCrLf
        .InsertAfter "检测时间: " & Now & vbCrLf
        .InsertAfter "总计文件: " & reportRows.Count & vbCrLf & vbCrLf
        .ParagraphFormat.Alignment = wdAlignParagraphCenter
        .Font.Bold = True
        .Font.Size = 14
        .InsertParagraphAfter
    End With

    ' 创建表格表头
    Set tbl = reportDoc.Tables.Add(Range:=reportDoc.Characters.Last, NumRows:=1, NumColumns:=4)
    tbl.Borders.Enable = True
    tbl.Cell(1, 1).Range.Text = "文件路径"
    tbl.Cell(1, 2).Range.Text = "检测结果"
    tbl.Cell(1, 3).Range.Text = "命中内容"
    tbl.Cell(1, 4).Range.Text = "定位"

    For Each entry In reportRows
        tbl.Rows.Add
        rowIndex = tbl.Rows.Count
        tbl.Cell(rowIndex, 2).Range.Text = entry(1)
        tbl.Cell(rowIndex, 3).Range.Text = entry(2)
        If entry(1) = "包含高亮" Then
            reportDoc.Hyperlinks.Add Anchor:=tbl.Cell(rowIndex, 1).Range, Address:=CStr(entry(3)), TextToDisplay:=CStr(entry(3))
            tbl.Cell(rowIndex, 2).Range.Font.Color = wdColorRed
            tbl.Cell(rowIndex, 2).Range.Font.Bold = True
            Set buttonRange = tbl.Cell(rowIndex, 4).Range.Duplicate
            buttonRange.MoveEnd Unit:=wdCharacter, Count:=-1
            reportDoc.Fields.Add Range:=buttonRange, Type:=wdFieldMacroButton, _
                Text:="JumpToHighlightFromReport 双击跳转", PreserveFormatting:=False
        Else
            tbl.Cell(rowIndex, 1).Range.Text = entry(3)
            tbl.Cell(rowIndex, 2).Range.Font.Color = IIf(entry(1) = "无", wdColorGreen, wdColorGray50)
            tbl.Cell(rowIndex, 4).Range.Text = "--"
        End If
    Next entry
    tbl.AutoFitBehavior wdAutoFitWindow
End Sub

' 从批量检测报告的当前行读取文件路径，打开文档并定位到第一处高亮。
Sub JumpToHighlightFromReport()
    Dim reportCell As Cell
    Dim filePath As String
    Dim targetDoc As Document
    Dim openDoc As Document
    Dim firstHighlight As Range
    Dim detectionError As String

    On Error GoTo JumpError

    If Not Selection.Information(wdWithInTable) Then
        MsgBox "请在检测报告中双击“跳转”按钮。", vbExclamation
        Exit Sub
    End If

    Set reportCell = Selection.Rows(1).Cells(1)
    filePath = reportCell.Range.Text
    filePath = Replace(filePath, Chr(13), "")
    filePath = Replace(filePath, Chr(7), "")
    filePath = Trim(filePath)

    If Len(filePath) = 0 Or Dir(filePath) = "" Then
        MsgBox "未找到对应文件：" & vbCrLf & filePath, vbExclamation
        Exit Sub
    End If

    For Each openDoc In Documents
        If StrComp(openDoc.FullName, filePath, vbTextCompare) = 0 Then
            Set targetDoc = openDoc
            Exit For
        End If
    Next openDoc

    If targetDoc Is Nothing Then
        Set targetDoc = Documents.Open(fileName:=filePath, AddToRecentFiles:=False)
    End If

    targetDoc.Activate
    If TryFindFirstHighlight(targetDoc, firstHighlight, detectionError) Then
        firstHighlight.Select
        ActiveWindow.ScrollIntoView firstHighlight, True
    ElseIf Len(detectionError) > 0 Then
        MsgBox "检测失败：" & detectionError, vbExclamation
    Else
        MsgBox "文档中已找不到高亮内容，可能在生成报告后被修改。", vbInformation
    End If
    Exit Sub

JumpError:
    MsgBox "跳转失败：" & Err.Description, vbExclamation
End Sub

' ==========================================
' 辅助函数：检测单个文档是否包含高亮
' ==========================================
' 安全调用检测函数，并将检测异常与“没有高亮”区分开。
Function TryFindFirstHighlight(doc As Document, _
                               ByRef foundRange As Range, _
                               ByRef errorMessage As String) As Boolean
    On Error GoTo FindError

    Set foundRange = Nothing
    errorMessage = ""
    TryFindFirstHighlight = FindFirstHighlight(doc, foundRange)
    Exit Function

FindError:
    Set foundRange = Nothing
    errorMessage = Err.Description
    TryFindFirstHighlight = False
End Function

' 查找第一处含有可见内容的真实高亮。
' 纯空白、段落/单元格结束标记和隐藏文字不会被视为高亮内容。
Function FindFirstHighlight(doc As Document, ByRef foundRange As Range) As Boolean
    Dim rootStoryRange As Range
    Dim storyRange As Range
    Dim searchRange As Range
    Dim storyEnd As Long
    Dim scanStart As Long
    Dim nextStart As Long

    Set foundRange = Nothing
    FindFirstHighlight = False

    For Each rootStoryRange In doc.StoryRanges
        Set storyRange = rootStoryRange
        Do
            storyEnd = storyRange.End
            scanStart = storyRange.Start

            Do While scanStart < storyEnd
                Set searchRange = storyRange.Duplicate
                searchRange.SetRange Start:=scanStart, End:=storyEnd

                With searchRange.Find
                    .ClearFormatting
                    .Replacement.ClearFormatting
                    ' 逐字符查找，避免空文本格式查找在整段均为高亮时漏报。
                    .Text = "?"
                    .Forward = True
                    .Wrap = wdFindStop
                    .Format = True
                    .MatchWildcards = True
                    .Highlight = True
                End With

                If Not searchRange.Find.Execute Then Exit Do

                If IsVisibleHighlightCharacter(searchRange) Then
                    Set foundRange = ExpandVisibleHighlightRange(storyRange, searchRange)
                    FindFirstHighlight = True
                    Exit Function
                End If

                ' 当前命中只有不可见字符时，越过它继续查找本故事范围。
                nextStart = searchRange.End
                If nextStart <= scanStart Then nextStart = scanStart + 1
                If nextStart >= storyEnd Then Exit Do
                scanStart = nextStart
            Loop

            Set storyRange = storyRange.NextStoryRange
        Loop While Not storyRange Is Nothing
    Next rootStoryRange
End Function

' 从首个可见高亮字符开始，扩展到相邻的可见高亮字符，便于跳转和生成摘要。
Private Function ExpandVisibleHighlightRange(ByVal storyRange As Range, _
                                             ByVal firstCharacter As Range) As Range
    Dim characterRange As Range
    Dim visibleEnd As Long

    Set ExpandVisibleHighlightRange = firstCharacter.Duplicate
    visibleEnd = firstCharacter.End

    Do While visibleEnd < storyRange.End
        Set characterRange = storyRange.Duplicate
        characterRange.SetRange Start:=visibleEnd, End:=visibleEnd + 1
        If Not IsVisibleHighlightCharacter(characterRange) Then Exit Do
        visibleEnd = characterRange.End
    Loop

    ExpandVisibleHighlightRange.End = visibleEnd
End Function

' 判断字符是否是用户可见的高亮内容，而不是隐藏文字或格式控制字符。
Private Function IsVisibleHighlightCharacter(ByVal characterRange As Range) As Boolean
    Dim characterText As String
    Dim characterCode As Long

    If characterRange.Font.Hidden = True Then Exit Function
    If characterRange.HighlightColorIndex = wdNoHighlight Then Exit Function

    characterText = characterRange.Text
    If Len(characterText) = 0 Then Exit Function

    characterCode = AscW(Left$(characterText, 1))
    If characterCode < 0 Then characterCode = characterCode + 65536

    Select Case characterCode
        Case 0 To 32, 160, &H200B, &H200C, &H200D, &H2060, &HFEFF
            Exit Function
    End Select

    IsVisibleHighlightCharacter = True
End Function

' 生成报告中的故事范围类型和命中文本摘要。
Private Function GetHighlightSummary(ByVal highlightRange As Range) As String
    Dim summaryText As String

    If highlightRange Is Nothing Then
        GetHighlightSummary = "--"
        Exit Function
    End If

    summaryText = highlightRange.Text
    summaryText = Replace(summaryText, vbCr, " ")
    summaryText = Replace(summaryText, vbLf, " ")
    summaryText = Replace(summaryText, vbTab, " ")
    summaryText = Replace(summaryText, Chr$(7), " ")
    summaryText = Trim$(summaryText)
    If Len(summaryText) > 40 Then summaryText = Left$(summaryText, 40) & "..."

    GetHighlightSummary = GetStoryTypeName(highlightRange.StoryType) & "：" & summaryText
End Function

Private Function GetStoryTypeName(ByVal storyType As WdStoryType) As String
    Select Case storyType
        Case wdMainTextStory: GetStoryTypeName = "正文"
        Case wdFootnotesStory: GetStoryTypeName = "脚注"
        Case wdEndnotesStory: GetStoryTypeName = "尾注"
        Case wdCommentsStory: GetStoryTypeName = "批注"
        Case wdTextFrameStory: GetStoryTypeName = "文本框"
        Case wdEvenPagesHeaderStory, wdPrimaryHeaderStory, wdFirstPageHeaderStory
            GetStoryTypeName = "页眉"
        Case wdEvenPagesFooterStory, wdPrimaryFooterStory, wdFirstPageFooterStory
            GetStoryTypeName = "页脚"
        Case Else: GetStoryTypeName = "其他区域"
    End Select
End Function

