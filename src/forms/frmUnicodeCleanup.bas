Option Explicit
Private mPreviewDocument As Document
Private mPreviewScope As Range
Private mSnapshot As String
Private mScopeStart As Long, mScopeEnd As Long
Private mMask As Long, mSelectedOnly As Boolean
Private mPositions() As Long, mCount As Long

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    ClearUnicodePreview
    ReturnToMainAfterToolClose Me, Cancel, CloseMode
End Sub
' --------------------------------------------------------------
'  Invisible Unicode Cleaner
'  Finds and removes invisible Unicode characters that accumulate from
'  web copying, PDF conversion, and cross-platform editing: non-breaking
'  spaces, zero-width joiners/non-joiners, byte-order marks, soft hyphens,
'  and non-breaking hyphens.  Invisible to the eye but harmful to search,
'  sort, and automated processing.
' --------------------------------------------------------------
Private Sub UserForm_Initialize()
    optAll.GroupName = "UniMode"
    optNBSP.GroupName = "UniMode"
    optZeroWidth.GroupName = "UniMode"
    optCustom.GroupName = "UniMode"
    optScopeDocument.GroupName = "UniScope"
    optScopeSelection.GroupName = "UniScope"
    optAll.Value = True
    UpdateCustomVisibility
    ClearCustomChecks
    optScopeDocument.Caption = "Entire document"
    optScopeDocument.Value = True
    optScopeSelection.Caption = "Selected text only"
    RefreshScopeSelectionState Me, True
    optAll.Caption = "All invisible / problem characters"
    optNBSP.Caption = "Non-breaking spaces only"
    optZeroWidth.Caption = "Zero-width characters only"
    optCustom.Caption = "Custom"
    chkNBSP.Caption = "Non-breaking spaces (U+00A0)"
    chkZWSP.Caption = "Zero-width spaces (U+200B)"
    chkZWNJ.Caption = "Zero-width non-joiners (U+200C)"
    chkZWJ.Caption = "Zero-width joiners (U+200D)"
    chkBOM.Caption = "Byte order marks (U+FEFF)"
    chkSoftHyphen.Caption = "Soft hyphens (U+00AD)"
    chkNBHyphen.Caption = "Non-breaking hyphens (U+2011)"
    chkPreviewOnly.Caption = "Preview only (highlight, do not change)"
    LayoutUnicodeForm
End Sub
Private Sub LayoutUnicodeForm()
    LayoutCleanupToolForm Me
End Sub
Private Sub UpdateCustomVisibility()
    fraCustom.Visible = False
End Sub
Private Sub optAll_Click(): UpdateCustomVisibility: LayoutUnicodeForm: End Sub
Private Sub optNBSP_Click(): UpdateCustomVisibility: LayoutUnicodeForm: End Sub
Private Sub optZeroWidth_Click(): UpdateCustomVisibility: LayoutUnicodeForm: End Sub
Private Sub optCustom_Click(): UpdateCustomVisibility: LayoutUnicodeForm: End Sub
Private Sub cmdRiskPlacementUnicodeAll_Click(): ShowToolRiskChoiceExplanation "All invisible / problem characters", "Safe cleanup", "Sweeps the common invisible characters that interfere with search, wrapping, copying, and export.": End Sub
Private Sub cmdRiskPlacementUnicodeNBSP_Click(): ShowToolRiskChoiceExplanation "Non-breaking spaces only", "Safe cleanup", "Replaces non-breaking spaces with regular spaces while leaving other hidden characters alone.": End Sub
Private Sub cmdRiskPlacementUnicodeZeroWidth_Click(): ShowToolRiskChoiceExplanation "Zero-width characters only", "Safe cleanup", "Removes hidden zero-width characters that can split words and confuse search or cleanup.": End Sub
Private Sub cmdRiskPlacementUnicodeCustom_Click(): ShowToolRiskChoiceExplanation "Custom Unicode cleanup", "Inspect first", "Lets you combine individual invisible-character repairs. Preview first when you are not sure which hidden characters are present.": End Sub
Private Sub ClearCustomChecks()
    chkNBSP.Value = False: chkZWSP.Value = False: chkZWNJ.Value = False: chkZWJ.Value = False
    chkBOM.Value = False: chkSoftHyphen.Value = False: chkNBHyphen.Value = False
End Sub
Private Sub cmdSelectAll_Click()
    optCustom.Value = True
    UpdateCustomVisibility
    chkNBSP.Value = True
    chkZWSP.Value = True
    chkZWNJ.Value = True
    chkZWJ.Value = True
    chkBOM.Value = True
    chkSoftHyphen.Value = True
    chkNBHyphen.Value = True
    LayoutUnicodeForm
End Sub
Private Sub cmdDeselectAll_Click()
    optCustom.Value = True
    UpdateCustomVisibility
    ClearCustomChecks
    LayoutUnicodeForm
End Sub
Private Function UnicodeChar(ByVal codePoint As Long) As String
    If codePoint > &H7FFF Then
        UnicodeChar = ChrW$(codePoint - &H10000)
    Else
        UnicodeChar = ChrW$(codePoint)
    End If
End Function
Private Sub chkNBSP_Click(): LayoutUnicodeForm: End Sub
Private Sub chkZWSP_Click(): LayoutUnicodeForm: End Sub
Private Sub chkZWNJ_Click(): LayoutUnicodeForm: End Sub
Private Sub chkZWJ_Click(): LayoutUnicodeForm: End Sub
Private Sub chkBOM_Click(): LayoutUnicodeForm: End Sub
Private Sub chkSoftHyphen_Click(): LayoutUnicodeForm: End Sub
Private Sub chkNBHyphen_Click(): LayoutUnicodeForm: End Sub
Private Sub cmdPreview_Click()
    PreviewFromPanel
End Sub
Public Sub PreviewFromPanel()
    chkPreviewOnly.Value = True
    BeginPreviewActionIndicator Me
    cmdRun_Click
    EndPreviewActionIndicator
    chkPreviewOnly.Value = False
End Sub
Private Sub cmdReset_Click()
    ClearUnicodePreview
    UserForm_Initialize
    chkPreviewOnly.Value = False
End Sub
Public Sub RunAfterPreview()
    chkPreviewOnly.Value = False
    cmdRun_Click
End Sub
Private Sub ClearUnicodePreview()
    Set mPreviewDocument = Nothing
    Set mPreviewScope = Nothing
    mSnapshot = vbNullString
    mCount = 0
    Erase mPositions
End Sub

Private Function SelectedTypes() As Long
    If optAll.Value Then
        SelectedTypes = 127
    ElseIf optNBSP.Value Then
        SelectedTypes = 1
    ElseIf optZeroWidth.Value Then
        SelectedTypes = 30
    ElseIf optCustom.Value Then
        If chkNBSP.Value Then SelectedTypes = SelectedTypes Or 1
        If chkZWSP.Value Then SelectedTypes = SelectedTypes Or 2
        If chkZWNJ.Value Then SelectedTypes = SelectedTypes Or 4
        If chkZWJ.Value Then SelectedTypes = SelectedTypes Or 8
        If chkBOM.Value Then SelectedTypes = SelectedTypes Or 16
        If chkSoftHyphen.Value Then SelectedTypes = SelectedTypes Or 32
        If chkNBHyphen.Value Then SelectedTypes = SelectedTypes Or 64
    End If
End Function

Private Function UnicodeKind(ByVal ch As String) As Long
    ' Word can represent optional and nonbreaking hyphens as control characters.
    Select Case AscW(ch) And &HFFFF&
        Case &HA0: UnicodeKind = 1
        Case &H200B: UnicodeKind = 2
        Case &H200C: UnicodeKind = 4
        Case &H200D: UnicodeKind = 8
        Case &HFEFF&: UnicodeKind = 16
        Case &HAD, 31: UnicodeKind = 32
        Case &H2011, 30: UnicodeKind = 64
    End Select
End Function

Private Function UnicodeReplacement(ByVal kind As Long) As String
    Select Case kind
        Case 1: UnicodeReplacement = " "
        Case 2, 4, 8, 16: UnicodeReplacement = vbNullString
        Case 32, 64: UnicodeReplacement = "-"
        Case Else: Err.Raise 5, , "Unknown Unicode character."
    End Select
End Function

Private Function CandidateRange(ByVal idx As Long) As Range
    Dim pos As Long
    Dim hit As Range
    pos = mScopeStart + mPositions(idx) - 1
    Set hit = mPreviewDocument.Range(pos, pos + 1)
    If hit.Start <> pos Or hit.End <> pos + 1 Or StrComp(hit.Text, Mid$(mSnapshot, mPositions(idx), 1), vbBinaryCompare) <> 0 Then
        Err.Raise 5, , "Word could not match the exact text. Try a smaller plain-text selection."
    End If
    Set CandidateRange = hit
End Function

Private Sub ScanUnicode(ByVal scope As Range, ByVal mask As Long, ByVal selectedOnly As Boolean)
    Dim i As Long, kind As Long
    ClearUnicodePreview
    If mask = 0 Then Err.Raise 5, , "Select at least one Unicode character type."
    If scope.StoryType <> wdMainTextStory Then Err.Raise 5, , "Select text in the main document."
    Set mPreviewDocument = scope.Document
    Set mPreviewScope = scope.Duplicate
    mScopeStart = scope.Start
    mScopeEnd = scope.End
    mSnapshot = scope.Text
    mMask = mask
    mSelectedOnly = selectedOnly
    If Len(mSnapshot) <> mScopeEnd - mScopeStart Then
        Err.Raise 5, , "Word's text and range positions differ. Try a smaller plain-text selection."
    End If
    ReDim mPositions(1 To 64)
    For i = 1 To Len(mSnapshot)
        kind = UnicodeKind(Mid$(mSnapshot, i, 1))
        If (kind And mask) <> 0 Then
            If mCount >= 1000000 Then Err.Raise 5, , "Too many matches. Select a smaller range."
            mCount = mCount + 1
            If mCount > UBound(mPositions) Then ReDim Preserve mPositions(1 To 2 * UBound(mPositions))
            mPositions(mCount) = i
        End If
    Next i
End Sub

Private Function PreviewIsCurrent(ByVal mask As Long, ByVal selectedOnly As Boolean) As Boolean
    Dim scope As Range, hit As Range, idx As Long
    On Error GoTo Stale
    If mPreviewDocument Is Nothing Or mPreviewScope Is Nothing Then Exit Function
    If Not ActiveDocument Is mPreviewDocument Then Exit Function
    If mask <> mMask Or selectedOnly <> mSelectedOnly Then Exit Function
    ' Navigation changes Selection. Keep the exact range captured by Preview.
    If selectedOnly Then
        Set scope = mPreviewScope.Duplicate
    Else
        Set scope = mPreviewDocument.Content
    End If
    If scope.Start <> mScopeStart Or scope.End <> mScopeEnd Then Exit Function
    If StrComp(scope.Text, mSnapshot, vbBinaryCompare) <> 0 Then Exit Function
    For idx = 1 To mCount
        Set hit = CandidateRange(idx)
    Next idx
    PreviewIsCurrent = True
Stale:
End Function

Private Sub ApplyUnicode()
    Dim undoRec As UndoRecord, idx As Long, applyRange As Range
    Dim reason As String, opened As Boolean
    On Error GoTo Failed
    Set undoRec = Application.UndoRecord
    undoRec.StartCustomRecord "Cleanup Suite - Unicode Cleaner"
    opened = True
    For idx = mCount To 1 Step -1
        Set applyRange = CandidateRange(idx)
        applyRange.Text = UnicodeReplacement(UnicodeKind(applyRange.Text))
    Next idx
    undoRec.EndCustomRecord
    Exit Sub
Failed:
    reason = Err.Description
    On Error Resume Next
    If opened Then undoRec.EndCustomRecord
    On Error GoTo 0
    Err.Raise 5, , reason & vbCrLf & "If changes were made, use Word's Undo to restore the original text."
End Sub

Private Sub cmdRun_Click()
    If Not ActivateCleanupTargetDocument() Then Exit Sub
    If ActiveDocument.ProtectionType <> wdNoProtection Then
        MsgBox "This document is protected.", vbExclamation, "Document Protected"
        Exit Sub
    End If
    Dim previewOnly As Boolean, selectedOnly As Boolean, mask As Long
    Dim targetRange As Range, hit As Range, idx As Long, kind As Long
    Dim reason As String, started As Boolean
    On Error GoTo Failed
    previewOnly = chkPreviewOnly.Value
    selectedOnly = optScopeSelection.Value
    mask = SelectedTypes()
    If previewOnly Then ClearUnicodePreview
    If mask = 0 Then Err.Raise 5, , "No Unicode options selected."
    If Not GuardBeforeCleanup("Unicode Cleaner") Then Unload Me: Exit Sub
    If previewOnly Then
        If selectedOnly Then
            If Not optScopeSelection.Enabled Or Selection.Type <> wdSelectionNormal Then
                Err.Raise 5, , "Select one continuous range of text before previewing."
            End If
            Set targetRange = Selection.Range.Duplicate
        Else
            Set targetRange = ActiveDocument.Content
        End If
        ScanUnicode targetRange, mask, selectedOnly
        Dim previewRows As Collection
        Dim previewNBSP As Long, previewZWSP As Long, previewZWNJ As Long, previewZWJ As Long
        Dim previewBOM As Long, previewSoftHyphen As Long, previewNBHyphen As Long
        Dim includeNBSP As Boolean, includeZWSP As Boolean, includeZWNJ As Boolean, includeZWJ As Boolean
        Dim includeBOM As Boolean, includeSoftHyphen As Boolean, includeNBHyphen As Boolean
        includeNBSP = (mask And 1) <> 0
        includeZWSP = (mask And 2) <> 0
        includeZWNJ = (mask And 4) <> 0
        includeZWJ = (mask And 8) <> 0
        includeBOM = (mask And 16) <> 0
        includeSoftHyphen = (mask And 32) <> 0
        includeNBHyphen = (mask And 64) <> 0
        For idx = 1 To mCount
            Set hit = CandidateRange(idx)
            kind = UnicodeKind(hit.Text)
            Select Case kind
                Case 1: previewNBSP = previewNBSP + 1
                Case 2: previewZWSP = previewZWSP + 1
                Case 4: previewZWNJ = previewZWNJ + 1
                Case 8: previewZWJ = previewZWJ + 1
                Case 16: previewBOM = previewBOM + 1
                Case 32: previewSoftHyphen = previewSoftHyphen + 1
                Case 64: previewNBHyphen = previewNBHyphen + 1
            End Select
            ApplyPreviewHighlight hit
            If UnicodePreviewNeedsAdjacentFallback(hit.Text) Then HighlightUnicodeAdjacentCharacter hit, targetRange
        Next idx
        Set previewRows = NewPreviewSummaryRows()
        AddPreviewSummaryRow previewRows, "Non-breaking spaces", previewNBSP, False, (Not includeNBSP)
        AddPreviewSummaryRow previewRows, "Zero-width spaces", previewZWSP, False, (Not includeZWSP)
        AddPreviewSummaryRow previewRows, "Zero-width non-joiners", previewZWNJ, False, (Not includeZWNJ)
        AddPreviewSummaryRow previewRows, "Zero-width joiners", previewZWJ, False, (Not includeZWJ)
        AddPreviewSummaryRow previewRows, "Byte order marks", previewBOM, False, (Not includeBOM)
        AddPreviewSummaryRow previewRows, "Soft hyphens", previewSoftHyphen, False, (Not includeSoftHyphen)
        AddPreviewSummaryRow previewRows, "Non-breaking hyphens", previewNBHyphen, False, (Not includeNBHyphen)
        ShowPreviewActionsSummary Me, "Unicode Cleaner", previewRows
        Exit Sub
    End If
    If Not PreviewIsCurrent(mask, selectedOnly) Then
        Err.Raise 5, , "The document, range or options changed. No changes were applied. Run Preview again."
    End If
    If mCount > 0 Then
        MarkCleanupStart "Unicode Cleaner"
        started = True
        ApplyUnicode
        MarkCleanupEnd
        started = False
    End If
    ClearUnicodePreview
    MarkCleanupToolApplied
    Unload Me
    Exit Sub
Failed:
    reason = Err.Description
    On Error Resume Next
    If started Then MarkCleanupEnd
    If Not mPreviewDocument Is Nothing Then RemovePreviewHighlighting mPreviewDocument
    ClearUnicodePreview
    On Error GoTo 0
    MsgBox reason, vbExclamation, "Unicode Cleaner"
End Sub

Public Function SmokeUnicodeVba() As String
    Dim doc As Document, other As Document, before As String, probe As Range
    On Error GoTo Failed
    Set doc = Documents.Add
    doc.Content.Text = "A" & ChrW$(&HA0) & "B" & ChrW$(&H200B) & "C" & ChrW$(&H200C) & _
        "D" & ChrW$(&H200D) & "E" & ChrW$(&HFEFF&) & "F" & ChrW$(&HAD) & "G" & ChrW$(&H2011) & "H"
    before = doc.Content.Text
    ScanUnicode doc.Content, 127, False
    If mCount <> 7 Or Not PreviewIsCurrent(127, False) Then Err.Raise 5, , "Seven-type preview failed."
    If PreviewIsCurrent(1, False) Or PreviewIsCurrent(127, True) Then Err.Raise 5, , "Stale options accepted."
    Set other = Documents.Add
    If PreviewIsCurrent(127, False) Then Err.Raise 5, , "Wrong document accepted."
    other.Close wdDoNotSaveChanges
    Set other = Nothing
    doc.Activate
    doc.Range(0, 1).Text = "Z"
    If PreviewIsCurrent(127, False) Then Err.Raise 5, , "Same-length edit accepted."
    doc.Range(0, 1).Text = "A"
    Set probe = doc.Range(2, 8)
    ScanUnicode probe, 2, True
    If mCount <> 1 Or Not PreviewIsCurrent(2, True) Then Err.Raise 5, , "Selection preview failed."
    ApplyUnicode
    If doc.Content.Text <> Replace(before, ChrW$(&H200B), "") Then Err.Raise 5, , "Selection mismatch."
    doc.Undo
    If doc.Content.Text <> before Then Err.Raise 5, , "Selection undo failed."
    ScanUnicode doc.Content, 127, False
    If Not PreviewIsCurrent(127, False) Then Err.Raise 5, , "Cannot revalidate."
    ApplyUnicode
    If doc.Content.Text <> "A BCDEF-G-H" & vbCr Then Err.Raise 5, , "Apply mismatch."
    doc.Undo
    If doc.Content.Text <> before Then Err.Raise 5, , "One-step undo failed."
    SmokeUnicodeVba = "PASS|Unicode VBA|All types, selection, revalidation and undo."
    GoTo Finish
Failed:
    SmokeUnicodeVba = "FAIL|Unicode VBA|" & Err.Description
Finish:
    On Error Resume Next
    ClearUnicodePreview
    If Not other Is Nothing Then other.Close wdDoNotSaveChanges
    If Not doc Is Nothing Then doc.Close wdDoNotSaveChanges
End Function

Private Function UnicodePreviewNeedsAdjacentFallback(ByVal findText As String) As Boolean
    If findText = UnicodeChar(&H200C) Then
        UnicodePreviewNeedsAdjacentFallback = True
    ElseIf Not UnicodeFormattingMarksVisible() Then
        UnicodePreviewNeedsAdjacentFallback = (findText = UnicodeChar(&H200B) Or findText = UnicodeChar(&HFEFF))
    End If
End Function
Private Function UnicodeFormattingMarksVisible() As Boolean
    On Error Resume Next
    UnicodeFormattingMarksVisible = ActiveWindow.View.ShowAll
    On Error GoTo 0
End Function
Private Sub HighlightUnicodeAdjacentCharacter(ByVal matchRange As Range, ByVal scopeRange As Range)
    Dim markerRange As Range
    If matchRange.End < scopeRange.End Then
        Set markerRange = ActiveDocument.Range(matchRange.End, matchRange.End + 1)
    ElseIf matchRange.Start > scopeRange.Start Then
        Set markerRange = ActiveDocument.Range(matchRange.Start - 1, matchRange.Start)
    Else
        Exit Sub
    End If
    ApplyPreviewHighlight markerRange
End Sub
