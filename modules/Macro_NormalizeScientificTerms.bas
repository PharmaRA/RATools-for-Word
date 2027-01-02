Attribute VB_Name = "Macro_NormalizeScientificTerms"
Option Explicit

Private Const UNDO_RECORD_NAME As String = "Normalize Scientific Terms"

Public Sub NormalizeScientificTerms()
    NormalizeScientificTermsForCurrentTarget True
End Sub

Public Function NormalizeScientificTermsForCurrentTarget(Optional ByVal showMessage As Boolean = True) As Long
    Dim prevScreenUpdating As Boolean
    Dim screenStateSaved As Boolean
    Dim undoStarted As Boolean

    On Error GoTo ErrHandler

    Dim targetRange As Range
    Dim formattedCount As Long

    If Selection.Type = wdSelectionIP Then
        Set targetRange = ActiveDocument.Content
    Else
        Set targetRange = Selection.Range
    End If

    prevScreenUpdating = Application.ScreenUpdating
    screenStateSaved = True
    Application.ScreenUpdating = False
    undoStarted = StartUndoRecord()

    formattedCount = NormalizeScientificTermsInRange(targetRange)

    FinishUndoRecord undoStarted
    undoStarted = False
    Application.ScreenUpdating = prevScreenUpdating
    screenStateSaved = False

    NormalizeScientificTermsForCurrentTarget = formattedCount

    If showMessage Then
        MsgBox "Formatted " & formattedCount & " scientific term(s).", _
               vbInformation, "Normalize Scientific Terms"
    End If

    Exit Function

ErrHandler:
    Dim errDesc As String
    errDesc = Err.Description
    On Error Resume Next
    If undoStarted Then FinishUndoRecord undoStarted
    If screenStateSaved Then Application.ScreenUpdating = prevScreenUpdating
    On Error GoTo 0

    NormalizeScientificTermsForCurrentTarget = 0
    If showMessage Then
        MsgBox "Scientific term formatting failed: " & errDesc, _
               vbExclamation, "Normalize Scientific Terms"
    End If
End Function

Public Function NormalizeScientificTermsInRange(ByVal targetRange As Range) As Long
    If targetRange Is Nothing Then Exit Function
    If targetRange.Start >= targetRange.End Then Exit Function

    Dim regex As Object
    Dim doc As Document
    Dim para As Paragraph
    Dim segRange As Range
    Dim targetStart As Long
    Dim targetEnd As Long
    Dim pStart As Long
    Dim pEnd As Long
    Dim formattedCount As Long

    Set doc = targetRange.Document
    targetStart = targetRange.Start
    targetEnd = targetRange.End

    Set regex = CreateObject("VBScript.RegExp")
    regex.Global = True
    regex.IgnoreCase = False

    ' Process paragraph by paragraph (including table cells) so table cell/row
    ' markers (CR+BEL = 2 chars in .Text vs 1 story position) never shift offsets.
    For Each para In targetRange.Paragraphs
        pStart = para.Range.Start
        pEnd = para.Range.End
        If pStart < targetStart Then pStart = targetStart
        If pEnd > targetEnd Then pEnd = targetEnd

        If pStart < pEnd Then
            Set segRange = doc.Range(pStart, pEnd)
            formattedCount = formattedCount + ProcessParagraphSegment(doc, segRange, regex)
        End If
    Next para

    NormalizeScientificTermsInRange = formattedCount
End Function

Private Function ProcessParagraphSegment(ByVal doc As Document, _
                                         ByVal segRange As Range, _
                                         ByVal regex As Object) As Long
    If segRange.Fields.Count = 0 Then
        ProcessParagraphSegment = FormatPlainSegment(doc, segRange, regex)
        Exit Function
    End If

    ' Split around Word fields so field codes are protected and text outside fields
    ' stays 1:1 aligned with story character coordinates.
    Dim cursor As Long
    Dim segEnd As Long
    Dim fld As Field
    Dim fldStart As Long
    Dim fldEnd As Long
    Dim subRange As Range
    Dim totalCount As Long

    cursor = segRange.Start
    segEnd = segRange.End

    For Each fld In segRange.Fields
        fldStart = GetFieldFullStart(fld)
        fldEnd = GetFieldFullEnd(fld)

        If fldStart > cursor Then
            If fldStart > segEnd Then fldStart = segEnd
            Set subRange = doc.Range(cursor, fldStart)
            totalCount = totalCount + FormatPlainSegment(doc, subRange, regex)
        End If

        If fldEnd > cursor Then
            cursor = fldEnd
        End If
        If cursor >= segEnd Then Exit For
    Next fld

    If cursor < segEnd Then
        Set subRange = doc.Range(cursor, segEnd)
        totalCount = totalCount + FormatPlainSegment(doc, subRange, regex)
    End If

    ProcessParagraphSegment = totalCount
End Function

Private Function GetFieldFullStart(ByVal fld As Field) As Long
    Dim pos As Long
    pos = fld.Code.Start - 1
    If pos < 0 Then pos = 0
    GetFieldFullStart = pos
End Function

Private Function GetFieldFullEnd(ByVal fld As Field) As Long
    Dim endPos As Long
    Dim resEnd As Long

    endPos = fld.Code.End + 1
    On Error Resume Next
    If Not fld.Result Is Nothing Then
        resEnd = fld.Result.End + 1
        If Err.Number = 0 Then
            If resEnd > endPos Then endPos = resEnd
        End If
    End If
    Err.Clear
    On Error GoTo 0

    GetFieldFullEnd = endPos
End Function

Private Function FormatPlainSegment(ByVal doc As Document, _
                                    ByVal segRange As Range, _
                                    ByVal regex As Object) As Long
    Dim sourceText As String
    Dim textLen As Long
    Dim effLen As Long
    Dim storyLen As Long
    Dim directIndexOk As Boolean

    sourceText = segRange.Text
    textLen = Len(sourceText)
    If textLen < 2 Then Exit Function

    ' Skip end-of-row / empty-cell markers quickly.
    effLen = textLen
    If Right$(sourceText, 2) = vbCr & Chr$(7) Then
        effLen = effLen - 1
        If textLen = 2 Then Exit Function
    End If

    storyLen = segRange.End - segRange.Start
    directIndexOk = (effLen = storyLen)

    Dim candStarts() As Long
    Dim candLengths() As Long
    Dim candBaseLengths() As Long
    Dim candCount As Long
    Dim candCap As Long

    Dim symInf As String
    Dim symTau As String
    Dim symLambda As String
    Dim symAlpha As String
    Dim symBeta As String
    Dim symGamma As String
    Dim symHalf As String
    Dim sep As String
    Dim greekChars As String
    Dim wordCls As String
    Dim lb As String
    Dim rb As String
    Dim cQual As String
    Dim cCommaGuard As String
    Dim hlPhase As String
    Dim hasUpperT As Boolean
    Dim hasLowerT As Boolean

    symInf = ChrW$(&H221E)     ' infinity
    symTau = ChrW$(&H3C4)      ' tau
    symLambda = ChrW$(&H3BB)   ' lambda
    symAlpha = ChrW$(&H3B1)    ' alpha
    symBeta = ChrW$(&H3B2)     ' beta
    symGamma = ChrW$(&H3B3)    ' gamma
    symHalf = ChrW$(&HBD)      ' 1/2 fraction

    sep = "[-" & ChrW$(&H2013) & ChrW$(&H2212) & "_]"
    greekChars = symAlpha & symBeta & symGamma & symLambda & symTau
    wordCls = "A-Za-z0-9_" & greekChars
    lb = "(^|[^" & wordCls & "])"
    rb = "(?=[^" & wordCls & "]|$)"

    candCap = 16
    ReDim candStarts(1 To candCap)
    ReDim candLengths(1 To candCap)
    ReDim candBaseLengths(1 To candCap)
    candCount = 0

    ' 1. Exposure & moment curves (AUC, AUMC, AUEC, AURC, MRT) including WinNonlin/CDISC forms.
    If InStr(1, sourceText, "AUC", vbBinaryCompare) > 0 Then
        CollectAreaMrtPatterns regex, sourceText, _
            "AUC", True, "ss|SS|partial|extra|obs|pred|t|p|u", _
            lb, rb, sep, symInf, symTau, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If
    If InStr(1, sourceText, "AUMC", vbBinaryCompare) > 0 Then
        CollectAreaMrtPatterns regex, sourceText, _
            "AUMC", True, "obs|pred", _
            lb, rb, sep, symInf, symTau, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If
    If InStr(1, sourceText, "AUEC", vbBinaryCompare) > 0 Then
        CollectAreaMrtPatterns regex, sourceText, _
            "AUEC", True, "ss|SS|obs|pred", _
            lb, rb, sep, symInf, symTau, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If
    If InStr(1, sourceText, "AURC", vbBinaryCompare) > 0 Then
        CollectAreaMrtPatterns regex, sourceText, _
            "AURC", True, "obs|pred", _
            lb, rb, sep, symInf, symTau, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If
    If InStr(1, sourceText, "MRT", vbBinaryCompare) > 0 Then
        CollectAreaMrtPatterns regex, sourceText, _
            "MRT", False, "iv|IV|po|PO|sc|SC|im|IM|ev|EV|ex|EX|ss|SS|obs|pred", _
            lb, rb, sep, symInf, symTau, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If

    ' 2. Concentration parameters (Cmax, Cmin, Css, Clast, Ctrough, Ctau, C24h, etc.).
    If InStr(1, sourceText, "C", vbBinaryCompare) > 0 Then
        cQual = "((_|,)(free|obs|pred|tau|TAU|" & symTau & "|ss|D|u))"
        cCommaGuard = "(?!,(trough|free|obs|pred|max|min|avg|ave|tau|TAU|" & symTau & "|av|ss|D|u)[A-Za-z0-9_])"
        CollectPatternMatches regex, sourceText, _
            lb & "(C(_?(trough|total|plasma|blood|peak|pred|last|free|max|min|avg|ave|tau|TAU|pre|obs|inf|INF|end|eff|tot|av|" & _
            symTau & "|0|t)|_(u|p|b))" & cQual & "?" & cQual & "?)" & rb & cCommaGuard, _
            1, candStarts, candLengths, candBaseLengths, candCount, candCap
        CollectPatternMatches regex, sourceText, _
            lb & "(C_?ss((_|,)(trough|free|obs|pred|max|min|avg|ave|av|D|u))?((_|,)(obs|pred|D|u))?)" & rb & cCommaGuard, _
            1, candStarts, candLengths, candBaseLengths, candCount, candCap
        CollectPatternMatches regex, sourceText, _
            lb & "(C_?[0-9]+(\.[0-9]+)?(hrs|hr|h|min|days|day|d)((_|,)(obs|pred|ss|u))?)" & rb & cCommaGuard, _
            1, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If

    ' 3. Half-life & time parameters (t1/2, T1/2_z, HL_Lambda_z, Tmax, tmax, Tlag, Tlast, Tm, etc.).
    hasUpperT = (InStr(1, sourceText, "T", vbBinaryCompare) > 0)
    hasLowerT = (InStr(1, sourceText, "t", vbBinaryCompare) > 0)
    If hasUpperT Or hasLowerT Then
        If InStr(1, sourceText, "1/2", vbBinaryCompare) > 0 Or InStr(1, sourceText, symHalf, vbBinaryCompare) > 0 Then
            hlPhase = "(lambda_z|Lambda_z|lambda_Z|Lambda_Z|" & symLambda & "z|" & symLambda & "Z|" & _
                      "alpha|beta|gamma|term|eff|abs|obs|pred|kel|ke|el|ss|z|Z|a|" & _
                      symAlpha & "|" & symBeta & "|" & symGamma & ")"
            CollectPatternMatches regex, sourceText, _
                lb & "([Tt]_?(1/2|" & symHalf & ")((_|,)?" & hlPhase & "((_|,)(obs|pred|ss))?)?)" & _
                rb & "(?!," & hlPhase & "[A-Za-z0-9_])", _
                1, candStarts, candLengths, candBaseLengths, candCount, candCap
        End If
        CollectPatternMatches regex, sourceText, _
            lb & "([Tt]_?(max|min|last|lag|inf)((_|,)(Rate|rate|obs|pred|tau|TAU|" & symTau & "|ss))?)" & _
            rb & "(?!,(Rate|rate|obs|pred|tau|TAU|" & symTau & "|ss)[A-Za-z0-9_])", _
            1, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If
    If InStr(1, sourceText, "HL_", vbBinaryCompare) > 0 Then
        CollectPatternMatches regex, sourceText, _
            lb & "(HL_(Lambda|lambda)_[zZ])" & rb, _
            2, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If
    If hasUpperT Then
        CollectPatternMatches regex, sourceText, _
            lb & "(T(_?(onset|agg|m[1-3]?)|_g))" & rb, _
            1, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If

    ' 4. Clearance parameters (Cl_obs, CL_obs, Cl_F_obs, CLz/F, CLint, CLr, CL/F_obs, etc.).
    If InStr(1, sourceText, "CL", vbBinaryCompare) > 0 Or InStr(1, sourceText, "Cl", vbBinaryCompare) > 0 Then
        CollectPatternMatches regex, sourceText, _
            lb & "((CL|Cl)(_?(z_F_obs|z_F_pred|F_obs|F_pred|F_ss|ss_F|z_obs|z_pred|total|tot|obs|pred|ren|bil|app|ss|cr|Cr|er|z)|" & _
            "_(int_u|int,u|int_h|int,h|int|NR|nr|iv|po|F|R|r|H|h|t|p|b|u|d|m|f|0))((_|,)(obs|pred|ss|F|u))?)" & _
            rb & "(?!,(obs|pred|ss|F|u)[A-Za-z0-9_])", _
            2, candStarts, candLengths, candBaseLengths, candCount, candCap
        If InStr(1, sourceText, "CL", vbBinaryCompare) > 0 Then
            CollectPatternMatches regex, sourceText, _
                lb & "(CL(int,app|int,mic|int,hep|int,u|int,h|int_u|int_h|int|u,int|u_int|nr|NR|iv|po|r|h|t|p|b|u|d|m|f|0)" & _
                "((_|,)(obs|pred|ss|u|h))?)" & rb & "(?!,(obs|pred|ss|u|h)[A-Za-z0-9_])", _
                2, candStarts, candLengths, candBaseLengths, candCount, candCap
        End If
        If InStr(1, sourceText, "/F", vbBinaryCompare) > 0 Then
            CollectPatternMatches regex, sourceText, _
                lb & "((CL|Cl)/F(_|,)(obs|pred|ss))" & rb & "(?!,(obs|pred|ss)[A-Za-z0-9_])", _
                4, candStarts, candLengths, candBaseLengths, candCount, candCap
        End If
    End If

    ' 5. Volume of distribution (Vz_obs, Vss_obs, Vz_F_obs, Vd, Vss, Vc, Vp, V1-V3, Vmax, etc.).
    If InStr(1, sourceText, "V", vbBinaryCompare) > 0 Then
        CollectPatternMatches regex, sourceText, _
            lb & "(V(_?(z_F_obs|z_F_pred|d_F_obs|d_F_pred|ss_F_obs|ss_F_pred|z_obs|z_pred|d_obs|d_pred|ss_obs|ss_pred|" & _
            "total|dss|area|beta|" & symBeta & "|max|app|tot|ss|z|d)|_(F_obs|F_pred|F|obs|pred))" & _
            "((_|,)(area|beta|" & symBeta & "|obs|pred|ss|F))?((_|,)(obs|pred))?)" & _
            rb & "(?!,(area|beta|" & symBeta & "|obs|pred|ss|F)[A-Za-z0-9_])", _
            1, candStarts, candLengths, candBaseLengths, candCount, candCap
        CollectPatternMatches regex, sourceText, _
            lb & "(V_?(p1|p2|c|p|[0-3]))" & rb, _
            1, candStarts, candLengths, candBaseLengths, candCount, candCap
        If InStr(1, sourceText, "V/F", vbBinaryCompare) > 0 Then
            CollectPatternMatches regex, sourceText, _
                lb & "(V/F(_|,)(obs|pred|ss))" & rb & "(?!,(obs|pred|ss)[A-Za-z0-9_])", _
                3, candStarts, candLengths, candBaseLengths, candCount, candCap
        End If
    End If

    ' 6. Terminal slope, rate constants & binding/equilibrium constants.
    If InStr(1, sourceText, symLambda, vbBinaryCompare) > 0 Then
        CollectPatternMatches regex, sourceText, _
            lb & "(" & symLambda & "_?(max|em|ex|z|Z|n|i|[1-3])((_|,)(lower|upper|obs|pred))?)" & _
            rb & "(?!,(lower|upper|obs|pred)[A-Za-z0-9_])", _
            1, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If
    If InStr(1, sourceText, "ambda_", vbBinaryCompare) > 0 Then
        CollectPatternMatches regex, sourceText, _
            lb & "((Lambda|lambda)_([zZ](_(intercept|lower|upper|obs|pred))?|max|em|ex))" & rb, _
            6, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If
    If InStr(1, sourceText, "k", vbBinaryCompare) > 0 Then
        CollectPatternMatches regex, sourceText, _
            lb & "(k(_?(inact|elim|off|abs|cat|deg|syn|int|obs|out|on|el|e0|tr|a|e|[0-9]+)|_(in|d|i|m|z|p|t)))" & rb, _
            1, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If
    If InStr(1, sourceText, "K", vbBinaryCompare) > 0 Then
        CollectPatternMatches regex, sourceText, _
            lb & "(K(_?(inact|puu|app|obs|eq|pu|0\.5|50|d|i|a|b|m|p)|_(p,uu|p_uu|D|I|A|B|M))" & _
            "((_|,)(app|obs|uu|u))?)" & rb & "(?!,(app|obs|uu|u)[A-Za-z0-9_])", _
            1, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If
    If InStr(1, sourceText, "p", vbBinaryCompare) > 0 Then
        If InStr(1, sourceText, "pK", vbBinaryCompare) > 0 Then
            CollectPatternMatches regex, sourceText, _
                lb & "(pK_?(a|b|d|i|w|m|e)[0-9]?)" & rb, _
                2, candStarts, candLengths, candBaseLengths, candCount, candCap
        End If
        CollectPatternMatches regex, sourceText, _
            lb & "(p[AD]_?(10|2))" & rb, _
            2, candStarts, candLengths, candBaseLengths, candCount, candCap
        CollectPatternMatches regex, sourceText, _
            lb & "(p(IC|EC|ED|ID|LD|LC|CC|TC|TD|GI)_?[0-9]+)" & rb, _
            3, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If

    ' 7. Pharmacology, toxicology, microbiology, PD, excretion & biopharmaceutics endpoints.
    CollectPatternMatches regex, sourceText, _
        lb & "((IC|EC|ED|ID|LD|LC|CC|TC|TD|GI)_?[0-9]+((_|,)(free|app|obs|ss|u))?)" & _
        rb & "(?!,(free|app|obs|ss|u)[A-Za-z0-9_])", _
        2, candStarts, candLengths, candBaseLengths, candCount, candCap
    CollectPatternMatches regex, sourceText, _
        lb & "((AC|DC|SC)_?(10|20|25|50|75|80|90|95|99)((_|,)(free|app|u))?)" & _
        rb & "(?!,(free|app|u)[A-Za-z0-9_])", _
        2, candStarts, candLengths, candBaseLengths, candCount, candCap
    CollectPatternMatches regex, sourceText, _
        lb & "((STD|MIC|MBC|MFC|MEC|MPC|BMD|EID|MID|TGI)_?[0-9]+)" & rb, _
        3, candStarts, candLengths, candBaseLengths, candCount, candCap
    CollectPatternMatches regex, sourceText, _
        lb & "((TCID|CCID|BMDL|BMDU)_?[0-9]+)" & rb, _
        4, candStarts, candLengths, candBaseLengths, candCount, candCap
    If InStr(1, sourceText, "E", vbBinaryCompare) > 0 Then
        CollectPatternMatches regex, sourceText, _
            lb & "(E_?(max|min|avg|ave|av|ss|0)((_|,)(obs|pred|ss|u))?)" & _
            rb & "(?!,(obs|pred|ss|u)[A-Za-z0-9_])", _
            1, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If
    If InStr(1, sourceText, "I", vbBinaryCompare) > 0 Then
        CollectPatternMatches regex, sourceText, _
            lb & "(I_?(max|min|0)((_|,)(free|gut|obs|pred|in|ss|u))?)" & _
            rb & "(?!,(free|gut|obs|pred|in|ss|u)[A-Za-z0-9_])", _
            1, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If
    If InStr(1, sourceText, "B", vbBinaryCompare) > 0 Or InStr(1, sourceText, "S", vbBinaryCompare) > 0 Then
        CollectPatternMatches regex, sourceText, _
            lb & "([BS]_?(max|min|0))" & rb, _
            1, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If
    If InStr(1, sourceText, "R", vbBinaryCompare) > 0 Then
        CollectPatternMatches regex, sourceText, _
            lb & "(R_?(max|min|acc|ac|AUC|Cmax|Cmin|0)((_|,)(Cmax|Cmin|AUC|obs|pred))?)" & _
            rb & "(?!,(Cmax|Cmin|AUC|obs|pred)[A-Za-z0-9_])", _
            1, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If
    If InStr(1, sourceText, "D", vbBinaryCompare) > 0 Then
        CollectPatternMatches regex, sourceText, _
            lb & "(D(_?(max|min)|_?[vxn](0\.[159]|10|50|90|95|99)))" & rb, _
            1, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If
    If InStr(1, sourceText, "d", vbBinaryCompare) > 0 Then
        CollectPatternMatches regex, sourceText, _
            lb & "(d_?[vxn](0\.[159]|10|50|90|95|99))" & rb, _
            1, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If
    If InStr(1, sourceText, "F", vbBinaryCompare) > 0 Then
        CollectPatternMatches regex, sourceText, _
            lb & "(F(_?(oral|max|min|abs|rel|bio|po|sc|im)|_[agh]))" & rb, _
            1, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If
    If InStr(1, sourceText, "P", vbBinaryCompare) > 0 Then
        CollectPatternMatches regex, sourceText, _
            lb & "(P_?(max|min|app|eff))" & rb, _
            1, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If
    If InStr(1, sourceText, "A", vbBinaryCompare) > 0 Then
        CollectPatternMatches regex, sourceText, _
            lb & "(A(_e|e((_|,)?(0" & sep & "(tlast|Tlast|t|T|inf|INF|last|LAST|tau|TAU|" & symInf & "|" & symTau & _
            "|[0-9]+(\.[0-9]+)?(hrs|hr|h|min|days|day|d)?)|total|last|inf|INF|" & symInf & "|tau|TAU|" & _
            symTau & "|tot|t)|_(obs|pred))))" & rb, _
            1, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If
    If InStr(1, sourceText, "f", vbBinaryCompare) > 0 Then
        CollectPatternMatches regex, sourceText, _
            lb & "(f(_?u((_|,)(plasma|blood|brain|mic|hep|inc|gut|p|b|t))?|up|ub|_[maghe]|" & _
            "e((_|,)?(0" & sep & "(tlast|Tlast|t|T|inf|INF|last|LAST|tau|TAU|" & symInf & "|" & symTau & _
            "|[0-9]+(\.[0-9]+)?(hrs|hr|h|min|days|day|d)?)|total|last|inf|INF|" & symInf & "|tau|TAU|" & _
            symTau & "|tot))))" & rb & "(?!,(plasma|blood|brain|mic|hep|inc|gut|p|b|t)[A-Za-z0-9_])", _
            1, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If

    If candCount = 0 Then Exit Function

    FormatPlainSegment = ApplyResolvedMatches( _
        doc, segRange, sourceText, directIndexOk, greekChars, _
        candStarts, candLengths, candBaseLengths, candCount)
End Function

Private Sub CollectAreaMrtPatterns(ByVal regex As Object, _
                                   ByVal sourceText As String, _
                                   ByVal baseName As String, _
                                   ByVal includeExtrap As Boolean, _
                                   ByVal extraSimpleSuffixes As String, _
                                   ByVal lb As String, _
                                   ByVal rb As String, _
                                   ByVal sep As String, _
                                   ByVal symInf As String, _
                                   ByVal symTau As String, _
                                   ByRef candStarts() As Long, _
                                   ByRef candLengths() As Long, _
                                   ByRef candBaseLengths() As Long, _
                                   ByRef candCount As Long, _
                                   ByRef candCap As Long)
    Dim baseLen As Long
    Dim qual As String
    Dim commaGuard As String

    baseLen = Len(baseName)
    qual = "((_|,)(obs|pred|ss|D|u))"
    commaGuard = "(?!,(obs|pred|ss|D|u)[A-Za-z0-9_])"

    ' 0-to-symbol intervals (e.g. AUC0-t, AUC0-tlast, AUC0-inf, AUC0-last, AUC0-tau, AUC0-infinity, AUC_0_inf).
    CollectPatternMatches regex, sourceText, _
        lb & "(" & baseName & "_?0" & sep & "(tlast|Tlast|last|LAST|inf|INF|all|ALL|tau|TAU|" & _
        symInf & "|" & symTau & "|t|T)" & qual & "?" & qual & "?)" & rb & commaGuard, _
        baseLen, candStarts, candLengths, candBaseLengths, candCount, candCap

    ' Numeric intervals (e.g. AUC0-24h, AUC0-24, AUC0-12h, AUC4-8h, AUC0-1.5h, AUC_0_24).
    CollectPatternMatches regex, sourceText, _
        lb & "(" & baseName & "_?[0-9]+(\.[0-9]+)?" & sep & "[0-9]+(\.[0-9]+)?(hrs|hr|h|min|days|day|d)?" & _
        qual & "?" & qual & "?)" & rb & commaGuard, _
        baseLen, candStarts, candLengths, candBaseLengths, candCount, candCap

    ' Symbolic partial intervals (e.g. AUCt1-t2, AUC_t1_t2).
    CollectPatternMatches regex, sourceText, _
        lb & "(" & baseName & "_?t1" & sep & "t2" & qual & "?" & qual & "?)" & rb & commaGuard, _
        baseLen, candStarts, candLengths, candBaseLengths, candCount, candCap

    ' Steady-state prefixed intervals (e.g. AUCss,0-tau, AUCss,0-24h, AUCss,tau).
    CollectPatternMatches regex, sourceText, _
        lb & "(" & baseName & "_?(ss|SS)(_|,)(0" & sep & "(tau|TAU|" & symTau & _
        "|[0-9]+(\.[0-9]+)?(hrs|hr|h|min|days|day|d)?)|tau|TAU|" & symTau & "|last|t))" & rb, _
        baseLen, candStarts, candLengths, candBaseLengths, candCount, candCap

    ' Named WinNonlin/CDISC suffixes (e.g. AUClast, AUCINF_obs, AUCINF_D_obs, AUC_TAU_D, MRTINF_obs).
    CollectPatternMatches regex, sourceText, _
        lb & "(" & baseName & "_?(last|LAST|all|ALL|inf|INF|" & symInf & "|tau|TAU|" & symTau & ")" & _
        qual & "?" & qual & "?)" & rb & commaGuard, _
        baseLen, candStarts, candLengths, candBaseLengths, candCount, candCap

    ' Extrapolation & back-extrapolation percentages (e.g. AUC_%Extrap_obs, AUC_TAU_%Extrap, %AUCextrap).
    If includeExtrap Then
        CollectPatternMatches regex, sourceText, _
            lb & "(" & baseName & "(_?(tau|TAU|" & symTau & "))?(_?%|_)(Back_Ext|back_ext|Extrap|extrap)" & _
            "((_|,)(obs|pred))?)" & rb & "(?!,(obs|pred)[A-Za-z0-9_])", _
            baseLen, candStarts, candLengths, candBaseLengths, candCount, candCap
        CollectPatternMatches regex, sourceText, _
            lb & "(" & baseName & "(Extrap|extrap|ex)((_|,)(obs|pred))?)" & _
            rb & "(?!,(obs|pred)[A-Za-z0-9_])", _
            baseLen, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If

    If Len(extraSimpleSuffixes) > 0 Then
        CollectPatternMatches regex, sourceText, _
            lb & "(" & baseName & "_?(" & extraSimpleSuffixes & "))" & rb, _
            baseLen, candStarts, candLengths, candBaseLengths, candCount, candCap
    End If
End Sub

Private Sub CollectPatternMatches(ByVal regex As Object, _
                                  ByVal sourceText As String, _
                                  ByVal pattern As String, _
                                  ByVal baseLength As Long, _
                                  ByRef candStarts() As Long, _
                                  ByRef candLengths() As Long, _
                                  ByRef candBaseLengths() As Long, _
                                  ByRef candCount As Long, _
                                  ByRef candCap As Long)
    Dim matches As Object
    Dim match As Object
    Dim prefixText As String
    Dim termText As String
    Dim relStart As Long
    Dim termLen As Long

    regex.Pattern = pattern
    Set matches = regex.Execute(sourceText)

    For Each match In matches
        prefixText = CStr(match.SubMatches(0))
        termText = CStr(match.SubMatches(1))
        relStart = match.FirstIndex + Len(prefixText)
        termLen = Len(termText)

        If termLen > baseLength Then
            candCount = candCount + 1
            If candCount > candCap Then
                candCap = candCap * 2
                ReDim Preserve candStarts(1 To candCap)
                ReDim Preserve candLengths(1 To candCap)
                ReDim Preserve candBaseLengths(1 To candCap)
            End If
            ' Store 0-based relative offsets within sourceText.
            candStarts(candCount) = relStart
            candLengths(candCount) = termLen
            candBaseLengths(candCount) = baseLength
        End If
    Next match
End Sub

Private Function ApplyResolvedMatches(ByVal doc As Document, _
                                      ByVal segRange As Range, _
                                      ByVal sourceText As String, _
                                      ByVal directIndexOk As Boolean, _
                                      ByVal greekChars As String, _
                                      ByRef candStarts() As Long, _
                                      ByRef candLengths() As Long, _
                                      ByRef candBaseLengths() As Long, _
                                      ByVal candCount As Long) As Long
    If candCount <= 0 Then Exit Function

    Dim accStarts() As Long
    Dim accEnds() As Long
    Dim accBaseLengths() As Long
    Dim accCount As Long
    Dim i As Long
    Dim s As Long
    Dim e As Long
    Dim pos As Long
    Dim formattedCount As Long
    Dim termLen As Long
    Dim termText As String
    Dim searchPos As Long
    Dim foundStart As Long
    Dim segStart As Long
    Dim segEnd As Long

    ' Prefer longest matches first, breaking ties by earliest start position.
    SortCandidatesByLengthDesc candStarts, candLengths, candBaseLengths, candCount

    ReDim accStarts(1 To candCount)
    ReDim accEnds(1 To candCount)
    ReDim accBaseLengths(1 To candCount)
    accCount = 0

    For i = 1 To candCount
        s = candStarts(i)
        e = s + candLengths(i)
        pos = FindInsertPosition(accStarts, accCount, s)

        If Not OverlapsAccepted(accStarts, accEnds, accCount, pos, s, e) Then
            InsertAccepted accStarts, accEnds, accBaseLengths, accCount, pos, s, e, candBaseLengths(i)
        End If
    Next i

    segStart = segRange.Start
    segEnd = segRange.End
    searchPos = segStart

    For i = 1 To accCount
        termLen = accEnds(i) - accStarts(i)
        If directIndexOk Then
            ApplyTermFormatting doc, segStart + accStarts(i), termLen, accBaseLengths(i)
            formattedCount = formattedCount + 1
        Else
            termText = Mid$(sourceText, accStarts(i) + 1, termLen)
            foundStart = LocateTermInSegment(doc, segStart, searchPos, segEnd, termText, greekChars)
            If foundStart >= 0 Then
                ApplyTermFormatting doc, foundStart, termLen, accBaseLengths(i)
                searchPos = foundStart + termLen
                formattedCount = formattedCount + 1
            End If
        End If
    Next i

    ApplyResolvedMatches = formattedCount
End Function

Private Function LocateTermInSegment(ByVal doc As Document, _
                                     ByVal segStart As Long, _
                                     ByVal searchStart As Long, _
                                     ByVal searchEnd As Long, _
                                     ByVal termText As String, _
                                     ByVal greekChars As String) As Long
    LocateTermInSegment = -1
    If searchStart >= searchEnd Then Exit Function

    Dim curStart As Long
    Dim findRange As Range
    Dim foundStart As Long
    Dim foundEnd As Long
    Dim leftOk As Boolean
    Dim rightOk As Boolean

    curStart = searchStart
    Do While curStart < searchEnd
        Set findRange = doc.Range(curStart, searchEnd)
        With findRange.Find
            .ClearFormatting
            .Replacement.ClearFormatting
            .Text = termText
            .Forward = True
            .Wrap = wdFindStop
            .Format = False
            .MatchCase = True
            .MatchWholeWord = False
            .MatchWildcards = False
            .MatchSoundsLike = False
            .MatchAllWordForms = False
            If Not .Execute Then Exit Do
        End With

        foundStart = findRange.Start
        foundEnd = findRange.End
        If foundStart < curStart Or foundEnd > searchEnd Then Exit Do

        leftOk = True
        If foundStart > segStart Then
            leftOk = Not IsWordChar(doc.Range(foundStart - 1, foundStart).Text, greekChars)
        End If

        rightOk = True
        If foundEnd < searchEnd Then
            rightOk = Not IsWordChar(doc.Range(foundEnd, foundEnd + 1).Text, greekChars)
        End If

        If leftOk And rightOk Then
            LocateTermInSegment = foundStart
            Exit Function
        End If

        curStart = foundStart + 1
    Loop
End Function

Private Function IsWordChar(ByVal ch As String, ByVal greekChars As String) As Boolean
    If Len(ch) <> 1 Then Exit Function
    Dim code As Long
    code = AscW(ch)
    If (code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Or _
       (code >= 48 And code <= 57) Or code = 95 Then
        IsWordChar = True
    ElseIf InStr(1, greekChars, ch, vbBinaryCompare) > 0 Then
        IsWordChar = True
    End If
End Function

Private Sub SortCandidatesByLengthDesc(ByRef starts() As Long, _
                                       ByRef lengths() As Long, _
                                       ByRef baseLengths() As Long, _
                                       ByVal count As Long)
    Dim gap As Long
    Dim i As Long
    Dim j As Long
    Dim tmpS As Long
    Dim tmpL As Long
    Dim tmpB As Long

    gap = count \ 2
    Do While gap > 0
        For i = gap + 1 To count
            tmpS = starts(i)
            tmpL = lengths(i)
            tmpB = baseLengths(i)
            j = i
            Do While j > gap
                If (lengths(j - gap) < tmpL) Or _
                   (lengths(j - gap) = tmpL And starts(j - gap) > tmpS) Then
                    starts(j) = starts(j - gap)
                    lengths(j) = lengths(j - gap)
                    baseLengths(j) = baseLengths(j - gap)
                    j = j - gap
                Else
                    Exit Do
                End If
            Loop
            starts(j) = tmpS
            lengths(j) = tmpL
            baseLengths(j) = tmpB
        Next i
        gap = gap \ 2
    Loop
End Sub

Private Function FindInsertPosition(ByRef accStarts() As Long, _
                                    ByVal accCount As Long, _
                                    ByVal targetStart As Long) As Long
    Dim lo As Long
    Dim hi As Long
    Dim mid As Long

    lo = 1
    hi = accCount + 1
    Do While lo < hi
        mid = (lo + hi) \ 2
        If accStarts(mid) < targetStart Then
            lo = mid + 1
        Else
            hi = mid
        End If
    Loop
    FindInsertPosition = lo
End Function

Private Function OverlapsAccepted(ByRef accStarts() As Long, _
                                  ByRef accEnds() As Long, _
                                  ByVal accCount As Long, _
                                  ByVal pos As Long, _
                                  ByVal s As Long, _
                                  ByVal e As Long) As Boolean
    If pos > 1 Then
        If accEnds(pos - 1) > s Then
            OverlapsAccepted = True
            Exit Function
        End If
    End If
    If pos <= accCount Then
        If accStarts(pos) < e Then
            OverlapsAccepted = True
            Exit Function
        End If
    End If
End Function

Private Sub InsertAccepted(ByRef accStarts() As Long, _
                           ByRef accEnds() As Long, _
                           ByRef accBaseLengths() As Long, _
                           ByRef accCount As Long, _
                           ByVal pos As Long, _
                           ByVal s As Long, _
                           ByVal e As Long, _
                           ByVal baseLength As Long)
    Dim k As Long
    For k = accCount To pos Step -1
        accStarts(k + 1) = accStarts(k)
        accEnds(k + 1) = accEnds(k)
        accBaseLengths(k + 1) = accBaseLengths(k)
    Next k
    accStarts(pos) = s
    accEnds(pos) = e
    accBaseLengths(pos) = baseLength
    accCount = accCount + 1
End Sub

Private Sub ApplyTermFormatting(ByVal doc As Document, _
                                ByVal termStart As Long, _
                                ByVal termLength As Long, _
                                ByVal baseLength As Long)
    Dim baseRange As Range
    Dim suffixRange As Range

    If baseLength <= 0 Or baseLength >= termLength Then Exit Sub

    Set baseRange = doc.Range(termStart, termStart + baseLength)
    baseRange.Font.Subscript = False

    Set suffixRange = doc.Range(termStart + baseLength, termStart + termLength)
    suffixRange.Font.Subscript = True
End Sub

Private Function StartUndoRecord() As Boolean
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord UNDO_RECORD_NAME
    StartUndoRecord = (Err.Number = 0)
    On Error GoTo 0
End Function

Private Sub FinishUndoRecord(ByVal started As Boolean)
    If Not started Then Exit Sub
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0
End Sub
