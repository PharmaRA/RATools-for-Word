VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmCaptionReference
   Caption         =   "生成题注与引用"
   ClientHeight    =   3540
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   6660
   OleObjectBlob   =   "frmCaptionReference.frx":0000
   StartUpPosition =   1
End
Attribute VB_Name = "frmCaptionReference"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================
' 生成题注与引用对话框
'
' 采用与其他 Fluent 弹窗一致的扁平双主题界面：
'   - 自定义扁平题注标签下拉选择器（无 Win95 3D 按钮与滚动条）
'   - 细滑块滚动条，支持鼠标滚轮、滑块拖动、轨道翻页与键盘导航
'   - 行内「新建标签」输入条，替代原生 InputBox
'   - 保留离屏原生控件（cboLabel / txtTitle / btnGenerate / btnCancel）契约
' =============================================

Private Const DROP_ROW_HEIGHT As Single = 21
Private Const DROP_ROW_STEP As Single = 22
Private Const DROP_MAX_VISIBLE As Long = 5

Private WithEvents mNewLabel As MSForms.CommandButton
Private WithEvents mGenerate As MSForms.CommandButton
Private WithEvents mCancel As MSForms.CommandButton
Private WithEvents mLabel As MSForms.ComboBox
Private WithEvents mTitle As MSForms.TextBox
Private WithEvents mTxtNewLabel As MSForms.TextBox

Private WithEvents mLblLabel As MSForms.Label
Private WithEvents mLblTitle As MSForms.Label
Private WithEvents mBgTitle As MSForms.Label
Private WithEvents mLblTitlePlaceholder As MSForms.Label
Private WithEvents mBgHint As MSForms.Label
Private mHintAccent As MSForms.Label
Private WithEvents mLblHint As MSForms.Label

' 扁平下拉触发器
Private mBgLabel As MSForms.Label
Private mLblSelected As MSForms.Label
Private mLblChevron As MSForms.Label
Private WithEvents mHitLabel As MSForms.Label

' 行内新建标签输入条
Private mBgNewLabel As MSForms.Label
Private WithEvents mLblNewPlaceholder As MSForms.Label
Private mFlatNewOk As clsFlatButton
Private mFlatNewCancel As clsFlatButton

' 扁平下拉弹出列表与细滑块滚动条
Private WithEvents mDropPopup As MSForms.Frame
Private WithEvents mDropScrollTrack As MSForms.Label
Private WithEvents mDropScrollThumb As MSForms.Label
Private mDropItems As Collection
Private mDropScrollMax As Single
Private mThumbDragging As Boolean
Private mThumbDragY As Single
Private mWheelRemainder As Long

Private mInsertionPoint As Range
Private mTitleFocused As Boolean
Private mNewLabelFocused As Boolean
Private mTriggerHovered As Boolean
Private mDropdownOpen As Boolean
Private mNewLabelMode As Boolean
Private mSyncingLabel As Boolean
Private mSelectedIndex As Long

Private mHoverButtons As Collection
Private mFlatNewLabel As clsFlatButton
Private mFlatGenerate As clsFlatButton
Private mFlatCancel As clsFlatButton

Private Sub UserForm_Initialize()
    Dim label As CaptionLabel

    Me.Caption = "生成题注与引用"
    Me.Width = 384
    Me.Height = 236

    Set mHoverButtons = New Collection
    Set mDropItems = New Collection
    mSelectedIndex = -1

    BuildControls

    mSyncingLabel = True
    For Each label In Application.CaptionLabels
        mLabel.AddItem label.Name
    Next label
    mLabel.Value = GetCaptionPairDefaultLabel()
    mSelectedIndex = mLabel.ListIndex
    mSyncingLabel = False

    LayoutControls
    RebuildDropdownItems
    SyncSelectedLabelUI
    UpdateTitlePlaceholder
    UpdateNewLabelPlaceholder
    ApplyTheme
End Sub

Private Sub UserForm_Activate()
    ApplyTheme
    On Error Resume Next
    If mNewLabelMode Then
        mTxtNewLabel.SetFocus
    Else
        mGenerate.SetFocus
    End If
    On Error GoTo 0
End Sub

Private Sub UserForm_Deactivate()
    DetachMacroListWheel
    mThumbDragging = False
End Sub

Private Sub UserForm_Terminate()
    DetachMacroListWheel
End Sub

Private Sub BuildControls()
    Set mLblLabel = Me.Controls.Add("Forms.Label.1", "lblLabel", True)
    With mLblLabel
        .Caption = "题注标签"
        .BackStyle = fmBackStyleTransparent
        .Font.Name = ThemeDefaultFontName()
        .Font.Size = 9
    End With

    ' 保留离屏原生 ComboBox 契约，供自动化测试读写 ListCount / Value
    Set mLabel = Me.Controls.Add("Forms.ComboBox.1", "cboLabel", True)
    With mLabel
        .Style = fmStyleDropDownList
        .Visible = False
        .TabStop = False
        .Move -500, -500, 10, 10
    End With

    ' 扁平下拉触发器
    Set mBgLabel = Me.Controls.Add("Forms.Label.1", "bgLabel", True)
    With mBgLabel
        .Caption = vbNullString
        .BackStyle = fmBackStyleOpaque
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleSingle
    End With

    Set mLblSelected = Me.Controls.Add("Forms.Label.1", "lblSelectedLabel", True)
    With mLblSelected
        .Caption = vbNullString
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .WordWrap = False
        .Font.Name = ThemeDefaultFontName()
        .Font.Size = 9.5
    End With

    ' 先设图标字体再写私用区码点，避免 MSForms 首次绘制缓存空白字形
    Set mLblChevron = Me.Controls.Add("Forms.Label.1", "lblLabelChevron", True)
    With mLblChevron
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .TextAlign = fmTextAlignCenter
        .WordWrap = False
        .Font.Name = ThemeIconFontName()
        .Font.Size = 8
        .Caption = ChrW$(&HE70D)
    End With

    Set mHitLabel = Me.Controls.Add("Forms.Label.1", "hitLabel", True)
    With mHitLabel
        .Caption = vbNullString
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
    End With

    ' 保留离屏原生按钮以兼容自动化测试（.Value = True）与 Enter / Esc 快捷键
    Set mNewLabel = Me.Controls.Add("Forms.CommandButton.1", "btnNewLabel", True)
    With mNewLabel
        .Caption = "新建标签"
        .TabStop = False
        .Move -500, -500, 10, 10
    End With

    Set mFlatNewLabel = CreateFlatButton(mHoverButtons, Me, "flatNewLabel", "新建标签", "secondary", "new_label", Me, 9)
    mFlatNewLabel.SetIcon ChrW$(&HE710), ThemeIconFontName(), 8
    mFlatNewLabel.SetToolTip "新增自定义题注标签"

    ' 行内新建标签输入条（默认隐藏）
    Set mBgNewLabel = Me.Controls.Add("Forms.Label.1", "bgNewLabel", True)
    mBgNewLabel.Visible = False

    Set mTxtNewLabel = Me.Controls.Add("Forms.TextBox.1", "txtNewLabel", True)
    With mTxtNewLabel
        .SelectionMargin = False
        .TabStop = False
        .Visible = False
    End With

    Set mLblNewPlaceholder = Me.Controls.Add("Forms.Label.1", "lblNewLabelPlaceholder", True)
    With mLblNewPlaceholder
        .Caption = "例如：附表、Table、Figure"
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .WordWrap = False
        .Font.Name = ThemeDefaultFontName()
        .Font.Size = 9
        .Visible = False
    End With

    Set mFlatNewOk = CreateFlatButton(mHoverButtons, Me, "flatNewOk", "确定", "primary", "new_label_ok", Me, 9)
    mFlatNewOk.SetVisible False

    Set mFlatNewCancel = CreateFlatButton(mHoverButtons, Me, "flatNewCancel", vbNullString, "secondary", "new_label_cancel", Me, 9)
    mFlatNewCancel.SetIcon ChrW$(&HE8BB), ThemeIconFontName(), 7.5
    mFlatNewCancel.SetToolTip "取消新建标签"
    mFlatNewCancel.SetVisible False

    ' 第二行：题注文字
    Set mLblTitle = Me.Controls.Add("Forms.Label.1", "lblTitle", True)
    With mLblTitle
        .Caption = "题注文字"
        .BackStyle = fmBackStyleTransparent
        .Font.Name = ThemeDefaultFontName()
        .Font.Size = 9
    End With

    Set mBgTitle = Me.Controls.Add("Forms.Label.1", "bgTitle", True)

    Set mTitle = Me.Controls.Add("Forms.TextBox.1", "txtTitle", True)
    With mTitle
        .SelectionMargin = False
        .TabIndex = 0
    End With

    Set mLblTitlePlaceholder = Me.Controls.Add("Forms.Label.1", "lblTitlePlaceholder", True)
    With mLblTitlePlaceholder
        .Caption = "可选，可留空后补"
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .WordWrap = False
        .Font.Name = ThemeDefaultFontName()
        .Font.Size = 9
    End With

    ' 提示卡片（带左侧主题色指示条）
    Set mBgHint = Me.Controls.Add("Forms.Label.1", "bgHint", True)

    Set mHintAccent = Me.Controls.Add("Forms.Label.1", "lblHintAccent", True)
    With mHintAccent
        .Caption = vbNullString
        .BackStyle = fmBackStyleOpaque
        .BorderStyle = fmBorderStyleNone
        .SpecialEffect = fmSpecialEffectFlat
    End With

    Set mLblHint = Me.Controls.Add("Forms.Label.1", "lblHint", True)
    With mLblHint
        .Caption = "将在光标处先生成交叉引用，再生成题注。" & vbCrLf & _
                   "生成后可剪切整段题注或引用，分别移到所需位置。" & vbCrLf & _
                   "引用仅显示标签和编号；题注文字可留空后补。"
        .BackStyle = fmBackStyleTransparent
        .WordWrap = True
        .Font.Name = ThemeDefaultFontName()
        .Font.Size = 8.5
    End With

    ' 底部按钮（离屏原生 Default / Cancel + 扁平视觉按钮）
    Set mGenerate = Me.Controls.Add("Forms.CommandButton.1", "btnGenerate", True)
    With mGenerate
        .Caption = "生成"
        .Default = True
        .TabStop = False
        .Move -500, -500, 10, 10
    End With

    Set mCancel = Me.Controls.Add("Forms.CommandButton.1", "btnCancel", True)
    With mCancel
        .Caption = "取消"
        .Cancel = True
        .TabStop = False
        .Move -500, -500, 10, 10
    End With

    Set mFlatGenerate = CreateFlatButton(mHoverButtons, Me, "flatGenerate", "生成", "primary", "generate", Me, 9)
    Set mFlatCancel = CreateFlatButton(mHoverButtons, Me, "flatCancel", "取消", "secondary", "cancel", Me, 9)

    ' 扁平下拉弹出面板（最后添加以处于顶层，默认隐藏）
    Set mDropPopup = Me.Controls.Add("Forms.Frame.1", "frmLabelPopup", True)
    With mDropPopup
        .Caption = vbNullString
        .BorderStyle = fmBorderStyleSingle
        .SpecialEffect = fmSpecialEffectFlat
        .ScrollBars = fmScrollBarsNone
        .Visible = False
    End With

    Set mDropScrollTrack = mDropPopup.Controls.Add("Forms.Label.1", "dropScrollTrack", True)
    With mDropScrollTrack
        .Caption = vbNullString
        .BackStyle = fmBackStyleOpaque
        .BorderStyle = fmBorderStyleNone
        .SpecialEffect = fmSpecialEffectFlat
        .Visible = False
    End With

    Set mDropScrollThumb = mDropPopup.Controls.Add("Forms.Label.1", "dropScrollThumb", True)
    With mDropScrollThumb
        .Caption = vbNullString
        .BackStyle = fmBackStyleOpaque
        .BorderStyle = fmBorderStyleNone
        .SpecialEffect = fmSpecialEffectFlat
        .Visible = False
    End With
End Sub

Private Sub LayoutControls()
    Dim pad As Single
    Dim w As Single
    Dim labelW As Single
    Dim fieldLeft As Single
    Dim fieldW As Single
    Dim row1Top As Single
    Dim row2Top As Single
    Dim rowH As Single
    Dim newBtnW As Single
    Dim comboW As Single
    Dim okW As Single
    Dim cancelNewW As Single
    Dim inlineGap As Single
    Dim newInputW As Single
    Dim hintTop As Single
    Dim hintH As Single
    Dim cardW As Single
    Dim btnTop As Single
    Dim btnH As Single
    Dim genW As Single
    Dim canW As Single
    Dim chrome As Single

    On Error Resume Next
    pad = 16
    w = Me.InsideWidth
    If w < 340 Then w = 340

    labelW = 54
    fieldLeft = pad + labelW + 8
    fieldW = w - fieldLeft - pad
    rowH = 24
    row1Top = 16
    row2Top = row1Top + rowH + 10

    mLblLabel.Move pad, row1Top + 5.5, labelW, 14

    newBtnW = 82
    comboW = fieldW - newBtnW - 8
    mBgLabel.Move fieldLeft, row1Top, comboW, rowH
    mLblSelected.Move fieldLeft + 8, row1Top + 5.5, comboW - 30, 14
    mLblChevron.Move fieldLeft + comboW - 23, row1Top + 6, 18, 12
    mHitLabel.Move fieldLeft, row1Top, comboW, rowH
    mFlatNewLabel.MoveTo fieldLeft + comboW + 8, row1Top, newBtnW, rowH

    okW = 48
    cancelNewW = 24
    inlineGap = 6
    newInputW = fieldW - okW - cancelNewW - inlineGap * 2
    mBgNewLabel.Move fieldLeft, row1Top, newInputW, rowH
    mTxtNewLabel.Move fieldLeft + 8, row1Top + 5.5, newInputW - 14, 14
    mLblNewPlaceholder.Move fieldLeft + 10.5, row1Top + 5.5, newInputW - 16, 14
    mFlatNewOk.MoveTo fieldLeft + newInputW + inlineGap, row1Top, okW, rowH
    mFlatNewCancel.MoveTo fieldLeft + newInputW + inlineGap + okW + inlineGap, row1Top, cancelNewW, rowH

    mLblTitle.Move pad, row2Top + 5.5, labelW, 14
    mBgTitle.Move fieldLeft, row2Top, fieldW, rowH
    mTitle.Move fieldLeft + 8, row2Top + 5.5, fieldW - 14, 14
    mLblTitlePlaceholder.Move fieldLeft + 8, row2Top + 5.5, fieldW - 14, 14

    hintTop = row2Top + rowH + 14
    hintH = 58
    cardW = w - pad * 2
    mBgHint.Move pad, hintTop, cardW, hintH
    mHintAccent.Move pad, hintTop + 1, 3, hintH - 2
    mLblHint.Move pad + 13, hintTop + 9.5, cardW - 22, hintH - 14

    btnTop = hintTop + hintH + 20
    btnH = 24
    genW = 74
    canW = 66
    mFlatGenerate.MoveTo w - pad - genW, btnTop, genW, btnH
    mFlatCancel.MoveTo w - pad - genW - 8 - canW, btnTop, canW, btnH

    chrome = Me.Height - Me.InsideHeight
    Me.Height = btnTop + btnH + 16 + chrome

    mDropPopup.Move fieldLeft, row1Top + rowH + 2, comboW, 4 + DROP_MAX_VISIBLE * DROP_ROW_STEP + 5

    ' 层级顺序
    mBgLabel.ZOrder 1
    mLblSelected.ZOrder 0
    mLblChevron.ZOrder 0
    mHitLabel.ZOrder 0

    mBgNewLabel.ZOrder 1
    mTxtNewLabel.ZOrder 0
    mLblNewPlaceholder.ZOrder 0

    mBgTitle.ZOrder 1
    mTitle.ZOrder 0
    mLblTitlePlaceholder.ZOrder 0

    mBgHint.ZOrder 1
    mHintAccent.ZOrder 0
    mLblHint.ZOrder 0

    mDropPopup.ZOrder 0
    On Error GoTo 0
End Sub

Public Sub ApplyTheme()
    Dim item As clsFlatDropdownItem

    On Error Resume Next
    ApplyFormBaseTheme Me

    If mNewLabelMode Then
        mLblLabel.ForeColor = ThemeAccentColor()
    Else
        mLblLabel.ForeColor = ThemeTextPrimaryColor()
    End If
    mLblTitle.ForeColor = ThemeTextPrimaryColor()

    RefreshTriggerStyle
    StyleFlatInputBackdrop mBgNewLabel, mNewLabelFocused
    StyleFlatTextBox mTxtNewLabel, 9.5
    mLblNewPlaceholder.ForeColor = ThemeTextMutedColor()

    StyleFlatInputBackdrop mBgTitle, mTitleFocused
    StyleFlatTextBox mTitle, 9.5
    mLblTitlePlaceholder.ForeColor = ThemeTextMutedColor()

    StyleFlatCard mBgHint
    mHintAccent.BackColor = ThemeAccentColor()
    mLblHint.ForeColor = ThemeTextMutedColor()

    With mDropPopup
        .BackColor = ThemeCardColor()
        .BorderColor = ThemePopupBorderColor()
    End With
    mDropScrollTrack.BackColor = ThemeCanvasColor()
    If mThumbDragging Then
        mDropScrollThumb.BackColor = ThemeAccentColor()
    Else
        mDropScrollThumb.BackColor = ThemeTextMutedColor()
    End If

    If Not mDropItems Is Nothing Then
        For Each item In mDropItems
            item.ApplyVisualState
        Next item
    End If

    RefreshHoverButtons mHoverButtons
    ApplyFormWindowChrome Me.Caption
    On Error GoTo 0
End Sub

Private Sub RefreshTriggerStyle()
    On Error Resume Next
    mBgLabel.BackColor = ThemeCardColor()
    If mDropdownOpen Or mTriggerHovered Then
        mBgLabel.BorderColor = ThemeAccentColor()
        mLblChevron.ForeColor = ThemeAccentColor()
    Else
        mBgLabel.BorderColor = ThemeBorderColor()
        mLblChevron.ForeColor = ThemeTextMutedColor()
    End If
    mLblSelected.ForeColor = ThemeTextPrimaryColor()
    If mDropdownOpen Then
        mLblChevron.Caption = ChrW$(&HE70E)
    Else
        mLblChevron.Caption = ChrW$(&HE70D)
    End If
    On Error GoTo 0
End Sub

Private Sub ClearDropdownItems()
    Dim item As clsFlatDropdownItem
    Dim i As Long

    On Error Resume Next
    If Not mDropItems Is Nothing Then
        For Each item In mDropItems
            item.Dispose
        Next item
        Set mDropItems = New Collection
    End If
    If Not mDropPopup Is Nothing Then
        For i = mDropPopup.Controls.Count - 1 To 0 Step -1
            If Left$(mDropPopup.Controls(i).Name, 2) = "dd" Then
                mDropPopup.Controls.Remove mDropPopup.Controls(i).Name
            End If
        Next i
    End If
    On Error GoTo 0
End Sub

Private Sub RebuildDropdownItems()
    Dim i As Long
    Dim rowW As Single
    Dim item As clsFlatDropdownItem

    ClearDropdownItems
    mWheelRemainder = 0
    mThumbDragging = False
    mDropPopup.ScrollTop = 0

    rowW = mDropPopup.InsideWidth - 8
    If rowW < 40 Then rowW = 40

    For i = 0 To mLabel.ListCount - 1
        Set item = New clsFlatDropdownItem
        item.Init mDropPopup, i, CStr(mLabel.List(i)), 4 + i * DROP_ROW_STEP, rowW, Me
        item.SetSelected (i = mSelectedIndex)
        mDropItems.Add item
    Next i

    UpdateDropdownMetrics
End Sub

Private Sub UpdateDropdownMetrics()
    Dim countRows As Long
    Dim visibleRows As Long
    Dim neededH As Single
    Dim desiredH As Single
    Dim maxH As Single
    Dim rowW As Single
    Dim item As clsFlatDropdownItem

    If mDropPopup Is Nothing Then Exit Sub
    countRows = mDropItems.Count
    If countRows <= 0 Then
        mDropScrollMax = 0
        mDropScrollTrack.Visible = False
        mDropScrollThumb.Visible = False
        Exit Sub
    End If

    neededH = 4 + countRows * DROP_ROW_STEP + 3
    visibleRows = countRows
    If visibleRows > DROP_MAX_VISIBLE Then visibleRows = DROP_MAX_VISIBLE
    maxH = 4 + DROP_MAX_VISIBLE * DROP_ROW_STEP + 5
    desiredH = 4 + visibleRows * DROP_ROW_STEP + 5
    If desiredH > maxH Then desiredH = maxH

    mDropPopup.ScrollBars = fmScrollBarsNone
    mDropPopup.Height = desiredH
    If countRows <= DROP_MAX_VISIBLE And neededH > mDropPopup.InsideHeight Then
        desiredH = desiredH + (neededH - mDropPopup.InsideHeight) + 1
        If desiredH > maxH Then desiredH = maxH
        mDropPopup.Height = desiredH
    End If

    mDropScrollMax = neededH - mDropPopup.InsideHeight
    If mDropScrollMax < 0 Then mDropScrollMax = 0

    If mDropScrollMax > 0 Then
        mDropPopup.ScrollHeight = neededH
        rowW = mDropPopup.InsideWidth - 16
    Else
        mDropPopup.ScrollTop = 0
        mDropPopup.ScrollHeight = mDropPopup.InsideHeight
        rowW = mDropPopup.InsideWidth - 8
    End If
    If rowW < 40 Then rowW = 40

    For Each item In mDropItems
        item.ResizeWidth rowW
    Next item

    mDropScrollTrack.Move mDropPopup.InsideWidth - 10, mDropPopup.ScrollTop + 4, 6, mDropPopup.InsideHeight - 8
    SetDropScrollTop mDropPopup.ScrollTop
End Sub

Private Sub UpdateDropScrollThumb()
    Dim thumbH As Single
    Dim travel As Single

    mDropScrollTrack.Visible = (mDropScrollMax > 0)
    mDropScrollThumb.Visible = (mDropScrollMax > 0)
    If mDropScrollMax <= 0 Then Exit Sub

    mDropScrollTrack.Top = mDropPopup.ScrollTop + 4
    thumbH = mDropScrollTrack.Height * mDropPopup.InsideHeight / (mDropPopup.InsideHeight + mDropScrollMax)
    If thumbH < 22 Then thumbH = 22
    If thumbH > mDropScrollTrack.Height Then thumbH = mDropScrollTrack.Height
    travel = mDropScrollTrack.Height - thumbH
    mDropScrollThumb.Move mDropScrollTrack.Left + 1, _
                          mDropScrollTrack.Top + travel * mDropPopup.ScrollTop / mDropScrollMax, _
                          4, thumbH
    mDropScrollTrack.ZOrder 0
    mDropScrollThumb.ZOrder 0
End Sub

Private Sub SetDropScrollTop(ByVal value As Single)
    If value < 0 Then value = 0
    If value > mDropScrollMax Then value = mDropScrollMax
    mDropPopup.ScrollTop = value
    UpdateDropScrollThumb
End Sub

Private Sub ScrollSelectedIntoView(Optional ByVal alignTopOnOpen As Boolean = False)
    Dim rowTop As Single
    Dim rowBottom As Single
    Dim anchorIdx As Long

    If mDropScrollMax <= 0 Or mSelectedIndex < 0 Then Exit Sub
    If alignTopOnOpen Then
        SetDropScrollTop mSelectedIndex * DROP_ROW_STEP
        Exit Sub
    End If

    rowTop = 4 + mSelectedIndex * DROP_ROW_STEP
    rowBottom = rowTop + DROP_ROW_HEIGHT
    If rowTop < mDropPopup.ScrollTop Then
        SetDropScrollTop mSelectedIndex * DROP_ROW_STEP
    ElseIf rowBottom > mDropPopup.ScrollTop + mDropPopup.InsideHeight Then
        anchorIdx = mSelectedIndex - DROP_MAX_VISIBLE + 1
        If anchorIdx < 0 Then anchorIdx = 0
        SetDropScrollTop anchorIdx * DROP_ROW_STEP
    End If
End Sub

Private Sub SyncSelectedLabelUI()
    Dim captionText As String
    Dim item As clsFlatDropdownItem

    If mSelectedIndex >= 0 And mSelectedIndex < mLabel.ListCount Then
        captionText = CStr(mLabel.List(mSelectedIndex))
    Else
        captionText = CStr(mLabel.Value)
    End If

    mLblSelected.Caption = captionText
    mHitLabel.ControlTipText = captionText

    If Not mDropItems Is Nothing Then
        For Each item In mDropItems
            item.SetSelected (item.RowIndex = mSelectedIndex)
        Next item
    End If
End Sub

Public Property Get IsDropdownOpen() As Boolean
    IsDropdownOpen = mDropdownOpen
End Property

Public Sub OpenDropdown()
    If mNewLabelMode Or mLabel.ListCount = 0 Then Exit Sub
    If mDropdownOpen Then Exit Sub

    mDropdownOpen = True
    mThumbDragging = False
    mWheelRemainder = 0
    ResetDropdownHover

    UpdateDropdownMetrics
    ScrollSelectedIntoView True

    mGenerate.Default = False
    mCancel.Cancel = False
    On Error Resume Next
    mGenerate.SetFocus
    On Error GoTo 0

    mDropPopup.Visible = True
    mDropPopup.ZOrder 0
    RefreshTriggerStyle
    AttachMacroListWheel Me, Me.Caption
End Sub

Public Sub CloseDropdown()
    If Not mDropdownOpen Then Exit Sub

    mDropdownOpen = False
    mThumbDragging = False
    DetachMacroListWheel
    ResetDropdownHover
    mDropPopup.Visible = False

    If Not mNewLabelMode Then
        mGenerate.Default = True
        mCancel.Cancel = True
    End If
    RefreshTriggerStyle
End Sub

Private Sub ToggleDropdown()
    If mDropdownOpen Then
        CloseDropdown
    Else
        OpenDropdown
    End If
End Sub

Public Sub SelectLabelAt(ByVal idx As Long)
    SelectDropdownIndex idx, False
End Sub

Private Sub SelectDropdownIndex(ByVal idx As Long, ByVal closeAfter As Boolean)
    If idx < 0 Or idx >= mLabel.ListCount Then Exit Sub

    mSelectedIndex = idx
    mSyncingLabel = True
    mLabel.ListIndex = idx
    mSyncingLabel = False

    SyncSelectedLabelUI
    If mDropdownOpen Then ScrollSelectedIntoView False
    If closeAfter Then CloseDropdown
End Sub

Public Function HandleListMouseWheel(ByVal pixelX As Long, ByVal pixelY As Long, _
                                     ByVal clientW As Long, ByVal clientH As Long, _
                                     ByVal delta As Long, ByVal scrollLines As Long) As Boolean
    Dim X As Single
    Dim Y As Single
    Dim steps As Long
    Dim distance As Single

    If Not Me.Visible Or Not mDropdownOpen Or clientW <= 0 Or clientH <= 0 Then Exit Function
    X = pixelX * Me.InsideWidth / clientW
    Y = pixelY * Me.InsideHeight / clientH
    If X < mDropPopup.Left Or X >= mDropPopup.Left + mDropPopup.Width Then Exit Function
    If Y < mDropPopup.Top Or Y >= mDropPopup.Top + mDropPopup.Height Then Exit Function

    HandleListMouseWheel = True
    If mDropScrollMax <= 0 Or scrollLines = 0 Then Exit Function
    mWheelRemainder = mWheelRemainder + delta
    steps = Fix(mWheelRemainder / 120)
    mWheelRemainder = mWheelRemainder - steps * 120
    If steps = 0 Then Exit Function

    If scrollLines = -1 Then
        distance = DROP_MAX_VISIBLE * DROP_ROW_STEP
    Else
        distance = DROP_ROW_STEP * scrollLines
    End If
    SetDropScrollTop mDropPopup.ScrollTop - steps * distance
End Function

Public Property Get IsNewLabelMode() As Boolean
    IsNewLabelMode = mNewLabelMode
End Property

Public Sub EnterNewLabelMode()
    If mNewLabelMode Then Exit Sub

    CloseDropdown
    mNewLabelMode = True
    mNewLabelFocused = True
    mTriggerHovered = False

    mLblLabel.Caption = "新建标签"
    mLblLabel.ForeColor = ThemeAccentColor()

    mBgLabel.Visible = False
    mLblSelected.Visible = False
    mLblChevron.Visible = False
    mHitLabel.Visible = False
    mFlatNewLabel.SetVisible False

    StyleFlatInputBackdrop mBgNewLabel, True
    mBgNewLabel.Visible = True
    mTxtNewLabel.Text = vbNullString
    mTxtNewLabel.Visible = True
    mTxtNewLabel.TabStop = True
    mFlatNewOk.SetVisible True
    mFlatNewCancel.SetVisible True

    mGenerate.Default = False
    mCancel.Cancel = False

    mBgNewLabel.ZOrder 1
    mTxtNewLabel.ZOrder 0
    mLblNewPlaceholder.ZOrder 0
    UpdateNewLabelPlaceholder

    On Error Resume Next
    mTxtNewLabel.SetFocus
    On Error GoTo 0
End Sub

Public Sub ExitNewLabelMode()
    If Not mNewLabelMode Then Exit Sub

    mNewLabelMode = False
    mNewLabelFocused = False

    mLblLabel.Caption = "题注标签"
    mLblLabel.ForeColor = ThemeTextPrimaryColor()

    mBgNewLabel.Visible = False
    mTxtNewLabel.Visible = False
    mTxtNewLabel.TabStop = False
    mLblNewPlaceholder.Visible = False
    mFlatNewOk.SetVisible False
    mFlatNewCancel.SetVisible False

    mBgLabel.Visible = True
    mLblSelected.Visible = True
    mLblChevron.Visible = True
    mHitLabel.Visible = True
    mFlatNewLabel.SetVisible True

    mGenerate.Default = True
    mCancel.Cancel = True
    RefreshTriggerStyle

    On Error Resume Next
    mGenerate.SetFocus
    On Error GoTo 0
End Sub

Private Function ConfirmNewLabel() As Boolean
    Dim value As String

    value = mTxtNewLabel.Text
    On Error GoTo Failed
    AddLabelChoice value
    ExitNewLabelMode
    ConfirmNewLabel = True
    Exit Function
Failed:
    MsgBox Err.Description, vbExclamation, "新建题注标签"
    On Error Resume Next
    mTxtNewLabel.SetFocus
    On Error GoTo 0
End Function

Private Sub UpdateTitlePlaceholder()
    On Error Resume Next
    mLblTitlePlaceholder.Visible = (Len(mTitle.Text) = 0 And Not mTitleFocused)
    On Error GoTo 0
End Sub

Private Sub UpdateNewLabelPlaceholder()
    On Error Resume Next
    mLblNewPlaceholder.Visible = (mNewLabelMode And Len(mTxtNewLabel.Text) = 0)
    On Error GoTo 0
End Sub

Private Sub ResetDropdownHover(Optional ByVal keepItem As Object = Nothing)
    Dim item As clsFlatDropdownItem

    If mDropItems Is Nothing Then Exit Sub
    For Each item In mDropItems
        If Not (item Is keepItem) Then item.ResetHover
    Next item
End Sub

Private Sub ResetTriggerHover()
    If Not mTriggerHovered Then Exit Sub
    mTriggerHovered = False
    RefreshTriggerStyle
End Sub

Public Sub OnHoverControlChanged(ByVal activeItem As Object)
    ResetHoverButtons mHoverButtons, activeItem
    ResetTriggerHover
    ResetDropdownHover
End Sub

Public Sub OnDropdownItemHover(ByVal activeItem As Object)
    ResetHoverButtons mHoverButtons
    ResetTriggerHover
    ResetDropdownHover activeItem
End Sub

Public Sub OnDropdownItemClick(ByVal idx As Long)
    SelectDropdownIndex idx, True
End Sub

Public Sub OnFlatButtonClick(ByVal actionKey As String)
    Select Case actionKey
        Case "new_label"
            mNewLabel_Click
        Case "new_label_ok"
            ConfirmNewLabel
        Case "new_label_cancel"
            ExitNewLabelMode
        Case "generate"
            mGenerate_Click
        Case "cancel"
            mCancel_Click
    End Select
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetHoverButtons mHoverButtons
    ResetTriggerHover
    ResetDropdownHover
End Sub

Private Sub UserForm_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mDropdownOpen Then CloseDropdown
End Sub

Private Sub mHitLabel_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    SetHandCursor
    ResetHoverButtons mHoverButtons
    ResetDropdownHover
    If Not mTriggerHovered Then
        mTriggerHovered = True
        RefreshTriggerStyle
    End If
End Sub

Private Sub mHitLabel_Click()
    ToggleDropdown
End Sub

Private Sub mDropPopup_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetHoverButtons mHoverButtons
    ResetTriggerHover
    ResetDropdownHover
End Sub

Private Sub mDropScrollTrack_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Or mDropScrollMax <= 0 Then Exit Sub
    If mDropScrollTrack.Top + Y < mDropScrollThumb.Top Then
        SetDropScrollTop mDropPopup.ScrollTop - DROP_MAX_VISIBLE * DROP_ROW_STEP
    Else
        SetDropScrollTop mDropPopup.ScrollTop + DROP_MAX_VISIBLE * DROP_ROW_STEP
    End If
End Sub

Private Sub mDropScrollThumb_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    mThumbDragging = True
    mThumbDragY = Y
    mDropScrollThumb.BackColor = ThemeAccentColor()
End Sub

Private Sub mDropScrollThumb_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim travel As Single

    SetHandCursor
    If Not mThumbDragging Or (Button And 1) = 0 Then Exit Sub
    travel = mDropScrollTrack.Height - mDropScrollThumb.Height
    If travel <= 0 Then Exit Sub
    SetDropScrollTop (mDropScrollThumb.Top - mDropScrollTrack.Top + Y - mThumbDragY) * mDropScrollMax / travel
End Sub

Private Sub mDropScrollThumb_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mThumbDragging = False
    mDropScrollThumb.BackColor = ThemeTextMutedColor()
End Sub

Private Sub mLblLabel_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mDropdownOpen Then CloseDropdown
End Sub

Private Sub mLblTitle_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mDropdownOpen Then CloseDropdown
End Sub

Private Sub mBgTitle_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mDropdownOpen Then CloseDropdown
    On Error Resume Next
    mTitle.SetFocus
    On Error GoTo 0
End Sub

Private Sub mBgTitle_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetHoverButtons mHoverButtons
    ResetTriggerHover
End Sub

Private Sub mLblTitlePlaceholder_Click()
    If mDropdownOpen Then CloseDropdown
    On Error Resume Next
    mTitle.SetFocus
    On Error GoTo 0
End Sub

Private Sub mLblNewPlaceholder_Click()
    On Error Resume Next
    mTxtNewLabel.SetFocus
    On Error GoTo 0
End Sub

Private Sub mBgHint_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mDropdownOpen Then CloseDropdown
End Sub

Private Sub mBgHint_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetHoverButtons mHoverButtons
    ResetTriggerHover
End Sub

Private Sub mLblHint_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If mDropdownOpen Then CloseDropdown
End Sub

Private Sub mLblHint_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ResetHoverButtons mHoverButtons
    ResetTriggerHover
End Sub

Private Sub mLabel_Change()
    If mSyncingLabel Then Exit Sub
    mSelectedIndex = mLabel.ListIndex
    SyncSelectedLabelUI
End Sub

Private Sub mTitle_Enter()
    If mDropdownOpen Then CloseDropdown
    mTitleFocused = True
    StyleFlatInputBackdrop mBgTitle, True
    UpdateTitlePlaceholder
End Sub

Private Sub mTitle_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    mTitleFocused = False
    StyleFlatInputBackdrop mBgTitle, False
    UpdateTitlePlaceholder
End Sub

Private Sub mTitle_Change()
    UpdateTitlePlaceholder
End Sub

Private Sub mTxtNewLabel_Enter()
    mNewLabelFocused = True
    StyleFlatInputBackdrop mBgNewLabel, True
    UpdateNewLabelPlaceholder
End Sub

Private Sub mTxtNewLabel_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    mNewLabelFocused = False
    StyleFlatInputBackdrop mBgNewLabel, False
    UpdateNewLabelPlaceholder
End Sub

Private Sub mTxtNewLabel_Change()
    UpdateNewLabelPlaceholder
End Sub

Private Sub mTxtNewLabel_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        ConfirmNewLabel
    ElseIf KeyCode = vbKeyEscape Then
        KeyCode = 0
        ExitNewLabelMode
    End If
End Sub

Private Sub mGenerate_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If mDropdownOpen Then
        If KeyCode = vbKeyDown Then
            If mSelectedIndex < mLabel.ListCount - 1 Then SelectDropdownIndex mSelectedIndex + 1, False
            KeyCode = 0
        ElseIf KeyCode = vbKeyUp Then
            If mSelectedIndex > 0 Then SelectDropdownIndex mSelectedIndex - 1, False
            KeyCode = 0
        ElseIf KeyCode = vbKeyReturn Or KeyCode = vbKeyEscape Or KeyCode = vbKeySpace Then
            KeyCode = 0
            CloseDropdown
        End If
    End If
End Sub

Public Sub SetInsertionPoint(ByVal target As Range)
    Set mInsertionPoint = target.Duplicate
End Sub

' 新标签在窗口中暂存，点击生成时才注册到 Word；取消不产生标签副作用。
Public Sub AddLabelChoice(ByVal value As String)
    Dim i As Long
    Dim rowW As Single
    Dim item As clsFlatDropdownItem

    value = NormalizeCaptionPairLabel(value)
    For i = 0 To mLabel.ListCount - 1
        If StrComp(mLabel.List(i), value, vbTextCompare) = 0 Then
            SelectDropdownIndex i, False
            Exit Sub
        End If
    Next i

    mSyncingLabel = True
    mLabel.AddItem value
    mSelectedIndex = mLabel.ListCount - 1
    mLabel.ListIndex = mSelectedIndex
    mSyncingLabel = False

    rowW = mDropPopup.InsideWidth - 8
    If rowW < 40 Then rowW = 40
    Set item = New clsFlatDropdownItem
    item.Init mDropPopup, mSelectedIndex, value, 4 + mSelectedIndex * DROP_ROW_STEP, rowW, Me
    mDropItems.Add item
    UpdateDropdownMetrics
    SyncSelectedLabelUI
End Sub

Private Sub mNewLabel_Click()
    EnterNewLabelMode
End Sub

Private Sub mGenerate_Click()
    Dim pair As Range

    CloseDropdown
    If mNewLabelMode Then
        If Len(Trim$(mTxtNewLabel.Text)) > 0 Then
            If Not ConfirmNewLabel() Then Exit Sub
        Else
            ExitNewLabelMode
        End If
    End If

    On Error GoTo Failed
    Set pair = InsertCaptionReferencePair(mInsertionPoint, CStr(mLabel.Value), mTitle.Text)
    RememberCaptionPairLabel CStr(mLabel.Value)
    pair.Collapse wdCollapseEnd
    pair.Select
    Me.Hide
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "生成题注与引用"
End Sub

Private Sub mCancel_Click()
    CloseDropdown
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    DetachMacroListWheel
    mThumbDragging = False
    ClearDropdownItems
    ClearHoverButtons mHoverButtons
    Set mFlatNewLabel = Nothing
    Set mFlatNewOk = Nothing
    Set mFlatNewCancel = Nothing
    Set mFlatGenerate = Nothing
    Set mFlatCancel = Nothing
    Set mDropScrollTrack = Nothing
    Set mDropScrollThumb = Nothing
    Set mDropPopup = Nothing
End Sub
