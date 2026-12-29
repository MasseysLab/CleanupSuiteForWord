Option Explicit

' Output format examples:
' PASS|Launcher|frmCleanupSuiteLauncher opened and exposed its main controls.
' FAIL|Preview Flow|Preview flow did not create frmPreviewActions.
' WARN|Visual review|Confirm the live Word forms still look visually clean.

Public Function RunAlphaSmokeChecklist(Optional ByVal repoRoot As String = "") As String
    Dim results As Collection
    Set results = New Collection

    If Len(Trim$(repoRoot)) = 0 Then repoRoot = SmokeRepoRoot()
    SmokeTrace "RunAlphaSmokeChecklist start"

    results.Add SmokeLauncherCheck()
    results.Add SmokeAllToolForms()
    SmokeTrace "Launcher check complete"
    results.Add SmokeDocumentTrimCheck()
    SmokeTrace "Document Trim check complete"
    results.Add SmokeUnicodeCheck()
    SmokeTrace "Unicode check complete"
    results.Add SmokeCapitalizationCheck()
    SmokeTrace "Capitalization check complete"
    results.Add SmokeCleanupTargetDocumentCheck()
    SmokeTrace "Cleanup target document check complete"
    results.Add SmokeParagraphHelpersCheck()
    SmokeTrace "Paragraph helper check complete"
    results.Add SmokeStructuralSafetyCheck()
    SmokeTrace "Structural safety check complete"
    results.Add SmokeHeaderFooterCheck()
    SmokeTrace "Header/Footer check complete"
    results.Add SmokeFormattingCleanerCheck()
    SmokeTrace "Formatting Cleaner check complete"
    results.Add SmokeStyleCleanupApplyCheck(repoRoot)
    SmokeTrace "Style Cleanup apply check complete"
    results.Add SmokeRiskControlsCheck()
    SmokeTrace "Risk controls check complete"
    results.Add SmokePreviewFlowCheck(repoRoot)
    SmokeTrace "Preview flow check complete"
    results.Add SmokePreviewSummaryTableCheck(repoRoot)
    SmokeTrace "Preview summary table check complete"
    results.Add SmokeResultLine("WARN", "Visual review", "Confirm the live Word forms still look visually clean and do not leave large wasted vertical space.")
    SmokeTrace "RunAlphaSmokeChecklist end"

    RunAlphaSmokeChecklist = JoinSmokeResults(results)
End Function

Public Function RunCapitalizationAlphaSmokeCheck() As String
    RunCapitalizationAlphaSmokeCheck = CStr(SmokeCapitalizationCheck())
End Function

Public Function RunCleanupTargetDocumentSmokeCheck() As String
    RunCleanupTargetDocumentSmokeCheck = CStr(SmokeCleanupTargetDocumentCheck())
End Function

Public Function RunStructuralSafetySmokeCheck() As String
    RunStructuralSafetySmokeCheck = CStr(SmokeStructuralSafetyCheck())
End Function

Public Function RunStructuralFixtureSmokeCheck() As String
    On Error GoTo Fail
    SmokeRequireValue ActiveDocument.Tables.Count >= 8, "The structural fixture does not contain the expected tables."
    SmokeRequireValue CleanupTableStructureIsSupported(ActiveDocument.Tables(1)), "The fixture's empty-row table was rejected."
    SmokeRequireValue Not CleanupTableRowHasMeaningfulContent(ActiveDocument.Tables(1).Rows(2)), "The fixture's empty row was not recognized."
    SmokeRequireValue CleanupTableStructureIsSupported(ActiveDocument.Tables(2)), "The fixture's empty-column table was rejected."
    SmokeRequireValue Not CleanupTableColumnHasMeaningfulContent(ActiveDocument.Tables(2), 2), "The fixture's empty column was not recognized."
    SmokeRequireValue Not CleanupTableStructureIsSupported(ActiveDocument.Tables(5)), "The fixture's merged table was accepted."
    SmokeRequireValue Not CleanupTableStructureIsSupported(ActiveDocument.Tables(6)), "The fixture's nested table was accepted."
    SmokeRequireValue CleanupTableStructureIsSupported(ActiveDocument.Tables(7)), "The fixture's single-column conversion table was rejected."
    SmokeRequireValue ActiveDocument.Tables(7).Columns.Count = 1, "The fixture's conversion candidate is not single-column."

    RunStructuralFixtureSmokeCheck = "PASS|Structural Fixture|Eligible rows, columns, and conversion tables were accepted while merged and nested structures were protected."
    Exit Function

Fail:
    RunStructuralFixtureSmokeCheck = "FAIL|Structural Fixture|" & Err.Description
End Function

Public Function RunPreviewLifecycleSmokeChecks() As String
    Dim originalDocument As Document
    Dim previewDocument As Document
    Dim otherDocument As Document
    Dim previewWindow As Window
    Dim panel As Object
    Dim rows As Collection
    Dim contentText As String
    Dim originalViewType As WdViewType
    Dim originalShowHighlight As Boolean
    Dim originalZoom As Long
    Dim originalScroll As Long
    Dim originalSelectionStart As Long
    Dim originalSelectionEnd As Long
    Dim otherViewType As WdViewType
    Dim scrollAvailable As Boolean
    Dim originalShade As Long
    Dim originalBrowseTarget As WdBrowseTarget
    Dim navigationStart As Long
    Dim navigationNextStart As Long
    Dim userHighlightRange As Range
    Dim plainHighlightRange As Range
    Dim mixedHighlightRange As Range
    Dim reviewFindingRange As Range
    Dim smokeStage As String
    Dim i As Long

    On Error GoTo SmokeFail
    Set originalDocument = ActiveDocument
    Set previewDocument = Documents.Add
    For i = 1 To 180
        contentText = contentText & "Preview lifecycle smoke paragraph " & CStr(i) & "." & vbCr
    Next i
    previewDocument.Content.Text = contentText
    previewDocument.Activate
    Set previewWindow = previewDocument.ActiveWindow
    previewWindow.View.ReadingLayout = False
    previewWindow.View.Type = wdPrintView
    previewWindow.View.Zoom.Percentage = 115
    previewWindow.Selection.SetRange 5, 12
    On Error Resume Next
    Err.Clear
    previewWindow.VerticalPercentScrolled = 35
    scrollAvailable = (Err.Number = 0)
    Err.Clear
    On Error GoTo SmokeFail
    originalViewType = previewWindow.View.Type
    smokeStage = "initial highlight visibility setup"
    previewWindow.View.ShowHighlight = False
    originalShowHighlight = previewWindow.View.ShowHighlight
    originalZoom = previewWindow.View.Zoom.Percentage
    If scrollAvailable Then originalScroll = previewWindow.VerticalPercentScrolled
    originalSelectionStart = previewWindow.Selection.Start
    originalSelectionEnd = previewWindow.Selection.End

    smokeStage = "first Preview ON"
    SmokeRequireValue BeginPreviewViewSession(), "Preview ON did not start a view session."
    SmokeRequireValue PreviewViewSessionIsActive(), "Preview ON did not mark the view session active."
    SmokeRequireValue previewWindow.View.ReadingLayout, "Preview ON did not enter Reading View."
    ' Word does not expose ShowHighlight while Reading View is active. The
    ' helper sets it immediately before the final Reading View transition.
    previewWindow.Selection.SetRange 30, 30
    smokeStage = "first Preview OFF restoration"
    RestorePreviewViewSession
    SmokeRequireValue Not PreviewViewSessionIsActive(), "Preview OFF left the view session active."
    SmokeRequireValue Not previewWindow.View.ReadingLayout, "Preview OFF did not leave Reading View."
    SmokeRequireValue previewWindow.View.Type = originalViewType, "Preview OFF did not restore the original view type."
    SmokeRequireValue previewWindow.View.ShowHighlight = originalShowHighlight, "Preview OFF did not restore highlight visibility."
    SmokeRequireValue previewWindow.View.Zoom.Percentage = originalZoom, "Preview OFF did not restore zoom."
    If scrollAvailable Then SmokeRequireValue previewWindow.VerticalPercentScrolled = originalScroll, "Preview OFF did not restore scroll position."
    SmokeRequireValue previewWindow.Selection.Start = originalSelectionStart And previewWindow.Selection.End = originalSelectionEnd, "Preview OFF did not restore the selection."
    RestorePreviewViewSession

    smokeStage = "existing Reading View setup"
    previewWindow.View.ReadingLayout = True
    smokeStage = "existing Reading View Preview ON"
    SmokeRequireValue BeginPreviewViewSession(), "An existing Reading View did not start a preview session."
    smokeStage = "existing Reading View restoration"
    RestorePreviewViewSession
    SmokeRequireValue previewWindow.View.ReadingLayout, "An existing Reading View was not preserved."
    previewWindow.View.ReadingLayout = False

    Set rows = NewPreviewSummaryRows()
    AddPreviewSummaryRow rows, "Smoke row", 1
    BeginPreviewChangeCollection
    Set userHighlightRange = previewDocument.Paragraphs(2).Range.Words(1).Duplicate
    userHighlightRange.HighlightColorIndex = wdYellow
    ApplyPreviewHighlight userHighlightRange
    Set plainHighlightRange = previewDocument.Paragraphs(150).Range.Words(1).Duplicate
    plainHighlightRange.HighlightColorIndex = wdNoHighlight
    ApplyPreviewHighlight plainHighlightRange
    Set panel = VBA.UserForms.Add("frmPreviewActions")
    originalBrowseTarget = Application.Browser.Target
    smokeStage = "Preview Actions configuration"
    panel.ConfigureSummary Nothing, "Preview OFF Smoke", rows
    SmokeRequireValue previewWindow.View.ReadingLayout, "Panel Preview ON did not enter Reading View."
    SmokeRequireValue panel.Controls("cmdPreviousChange").Visible, "Preview did not expose Previous change navigation."
    SmokeRequireValue panel.Controls("cmdPreviousPage").Visible, "Preview did not expose Previous page navigation."
    SmokeRequireValue panel.Controls("cmdNextPage").Visible, "Preview did not expose Next page navigation."
    SmokeRequireValue panel.Controls("cmdNextChange").Visible, "Preview did not expose Next change navigation."
    SmokeRequireValue panel.Controls("cmdPreviousChange").Width = panel.Controls("cmdPreviousPage").Width And _
                      panel.Controls("cmdPreviousPage").Width = panel.Controls("cmdNextPage").Width And _
                      panel.Controls("cmdNextPage").Width = panel.Controls("cmdNextChange").Width, "Preview navigation buttons are not equal width."
    SmokeRequireValue panel.Controls("cmdNextPage").BackColor = RGB(221, 235, 247), "Enabled Page navigation did not use pale blue."
    SmokeRequireValue panel.Controls("cmdNextChange").BackColor = RGB(255, 243, 205), "Enabled Change navigation did not use pale gold."
    navigationStart = previewWindow.Selection.Start
    panel.Controls("cmdNextChange").Value = True
    navigationNextStart = previewWindow.Selection.Start
    SmokeRequireValue navigationNextStart > navigationStart, "Next change did not skip to the next page containing a preview change."
    panel.Controls("cmdPreviousChange").Value = True
    SmokeRequireValue previewWindow.Selection.Start < navigationNextStart, "Previous change did not skip back to the prior changed page."
    navigationStart = previewWindow.Selection.Start
    panel.Controls("cmdNextPage").Value = True
    navigationNextStart = previewWindow.Selection.Start
    SmokeRequireValue navigationNextStart > navigationStart, "Next page did not advance the Reading View preview."
    panel.Controls("cmdPreviousPage").Value = True
    SmokeRequireValue previewWindow.Selection.Start < navigationNextStart, "Previous page did not move back in the Reading View preview."
    panel.Controls("cmdPreview").Value = True
    SmokeRequireValue Not PreviewViewSessionIsActive(), "Panel Preview OFF left the session active."
    SmokeRequireValue Not previewWindow.View.ReadingLayout, "Panel Preview OFF did not restore the view."
    SmokeRequireValue panel.Controls("cmdPreview").Caption = "Preview is OFF", "Panel Preview OFF did not update its state label."
    SmokeRequireValue Not panel.Controls("cmdPreview").Enabled, "Panel Preview OFF still exposed the unstable direct re-preview shortcut."
    SmokeRequireValue Not panel.Controls("cmdPreviousChange").Visible And Not panel.Controls("cmdPreviousPage").Visible And _
                      Not panel.Controls("cmdNextPage").Visible And Not panel.Controls("cmdNextChange").Visible, "Panel Preview OFF left navigation visible."
    SmokeRequireValue Application.Browser.Target = originalBrowseTarget, "Preview navigation did not restore Word's browse target."
    SmokeRequireValue userHighlightRange.HighlightColorIndex = wdYellow, "Preview OFF did not restore the user's original highlight."
    SmokeRequireValue plainHighlightRange.HighlightColorIndex = wdNoHighlight, "Preview OFF left a preview-owned highlight behind."
    SmokeCloseForm panel

    Set rows = NewPreviewSummaryRows()
    AddPreviewSummaryRow rows, "Protected markers", 1, True
    BeginPreviewReviewCollection
    Set reviewFindingRange = previewDocument.Paragraphs(90).Range.Words(1).Duplicate
    RegisterPreviewReviewFinding reviewFindingRange, "Protected marker", "Required Word structure; left unchanged."
    Set panel = VBA.UserForms.Add("frmPreviewActions")
    panel.ConfigureSummary Nothing, "Review Detail Smoke", rows
    SmokeRequireValue panel.Controls("cmdReviewDetails").Visible, "An active unhighlighted count did not expose Review details."
    SmokeRequireValue panel.Controls("cmdReviewDetails").Enabled, "Review details was not enabled for a locatable finding."
    panel.Controls("cmdReviewDetails").Value = True
    SmokeRequireValue previewWindow.Selection.Start = reviewFindingRange.Start, "Review details did not move to the registered finding."
    SmokeRequireValue InStr(1, panel.Controls("lblReviewContext").Caption, "Protected marker", vbTextCompare) > 0, "Review details did not show the finding label."
    SmokeRequireValue InStr(1, panel.Controls("lblReviewContext").Caption, "Required Word structure", vbTextCompare) > 0, "Review details did not show useful context."
    SmokeRequireValue panel.Controls("cmdReviewDetails").Caption = "Next detail", "A locatable finding did not expose the next-detail action."
    SmokeCloseForm panel

    Set rows = NewPreviewSummaryRows()
    AddPreviewSummaryRow rows, "Document properties", 2, True
    BeginPreviewReviewCollection
    Set panel = VBA.UserForms.Add("frmPreviewActions")
    panel.ConfigureSummary Nothing, "Document-Level Review Smoke", rows
    panel.Controls("cmdReviewDetails").Value = True
    SmokeRequireValue InStr(1, panel.Controls("lblReviewContext").Caption, "Document-level result", vbTextCompare) > 0, "A nonlocatable finding did not explain its document-level scope."
    SmokeRequireValue Not panel.Controls("cmdReviewDetails").Enabled, "A document-level explanation remained enabled after review."
    SmokeCloseForm panel

    Set rows = NewPreviewSummaryRows()
    AddPreviewSummaryRow rows, "Smoke row", 1
    Set panel = VBA.UserForms.Add("frmPreviewActions")
    panel.ConfigureSummary Nothing, "Apply Smoke", rows
    panel.Controls("cmdApply").Value = True
    SmokeRequireValue Not PreviewViewSessionIsActive(), "Apply left the preview session active."
    SmokeRequireValue Not previewWindow.View.ReadingLayout, "Apply did not restore the view."
    SmokeCloseForm panel

    Set rows = NewPreviewSummaryRows()
    AddPreviewSummaryRow rows, "Smoke row", 1
    originalShade = previewDocument.Paragraphs(1).Range.Shading.BackgroundPatternColor
    ApplyPreviewShading previewDocument.Paragraphs(1).Range
    Set mixedHighlightRange = previewDocument.Range(previewDocument.Paragraphs(2).Range.Words(1).Start, previewDocument.Paragraphs(2).Range.Words(2).End)
    previewDocument.Paragraphs(2).Range.Words(1).HighlightColorIndex = wdYellow
    previewDocument.Paragraphs(2).Range.Words(2).HighlightColorIndex = wdTurquoise
    ApplyPreviewHighlight mixedHighlightRange
    Set panel = VBA.UserForms.Add("frmPreviewActions")
    panel.ConfigureSummary Nothing, "Reconfigure Smoke", rows
    panel.Controls("cmdClear").Value = True
    SmokeRequireValue Not PreviewViewSessionIsActive(), "Reconfigure left the preview session active."
    SmokeRequireValue Not previewWindow.View.ReadingLayout, "Reconfigure did not restore the view."
    SmokeRequireValue previewDocument.Paragraphs(1).Range.Shading.BackgroundPatternColor = originalShade, "Reconfigure left preview paragraph shading behind."
    SmokeRequireValue previewDocument.Paragraphs(2).Range.Words(1).HighlightColorIndex = wdYellow, "Reconfigure did not restore the first mixed highlight color."
    SmokeRequireValue previewDocument.Paragraphs(2).Range.Words(2).HighlightColorIndex = wdTurquoise, "Reconfigure did not restore the second mixed highlight color."
    SmokeCloseForm panel

    Set rows = NewPreviewSummaryRows()
    AddPreviewSummaryRow rows, "Smoke row", 1
    previewDocument.Paragraphs(3).Range.Words(1).Bold = True
    originalShade = previewDocument.Paragraphs(3).Range.ParagraphFormat.Shading.BackgroundPatternColor
    ApplyPreviewShading previewDocument.Paragraphs(3).Range
    Set plainHighlightRange = previewDocument.Paragraphs(4).Range.Words(1).Duplicate
    plainHighlightRange.HighlightColorIndex = wdNoHighlight
    ApplyPreviewHighlight plainHighlightRange
    Set panel = VBA.UserForms.Add("frmPreviewActions")
    panel.ConfigureSummary Nothing, "Close Smoke", rows
    SmokeCloseForm panel
    SmokeRequireValue Not PreviewViewSessionIsActive(), "Panel unload left the preview session active."
    SmokeRequireValue Not previewWindow.View.ReadingLayout, "Panel unload did not restore the view."
    SmokeRequireValue previewDocument.Paragraphs(3).Range.ParagraphFormat.Shading.BackgroundPatternColor = originalShade, "Panel unload left mixed-format preview paragraph shading behind."
    SmokeRequireValue plainHighlightRange.HighlightColorIndex = wdNoHighlight, "Panel unload left preview highlighting behind."

    previewDocument.Activate
    SmokeRequireValue BeginPreviewViewSession(), "Switched-window smoke did not start a preview session."
    Set otherDocument = Documents.Add
    otherDocument.Content.Text = "Other document"
    otherDocument.Activate
    otherViewType = otherDocument.ActiveWindow.View.Type
    RestorePreviewViewSession
    SmokeRequireValue (ActiveDocument Is otherDocument), "Restoration stole focus from the newly active document."
    SmokeRequireValue otherDocument.ActiveWindow.View.Type = otherViewType, "Restoration changed the newly active window."
    SmokeRequireValue Not previewWindow.View.ReadingLayout, "Restoration did not clean the original preview window."

    BeginCleanupProgress "Progress Smoke", "Starting"
    SmokeRequireValue CleanupProgressIsActive(), "Progress begin did not activate the shared service."
    UpdateCleanupProgress "Checking", 2, 4
    EndCleanupProgress
    SmokeRequireValue Not CleanupProgressIsActive(), "Progress end left the shared service active."

    otherDocument.Close SaveChanges:=wdDoNotSaveChanges
    Set otherDocument = Nothing
    previewDocument.Activate
    SmokeRequireValue BeginPreviewViewSession(), "Closed-document smoke did not start a preview session."
    previewDocument.Close SaveChanges:=wdDoNotSaveChanges
    Set previewDocument = Nothing
    RestorePreviewViewSession
    SmokeRequireValue Not PreviewViewSessionIsActive(), "Closed-document cleanup left the session active."

    RunPreviewLifecycleSmokeChecks = "PASS|Preview Lifecycle|Reading View, equal Page/Change navigation, compact unhighlighted-detail review, user-highlight preservation, modeless Preview OFF, preview formatting, switched windows, closed documents, and progress cleanup passed."
    GoTo SmokeCleanup
SmokeFail:
    RunPreviewLifecycleSmokeChecks = "FAIL|Preview Lifecycle|" & smokeStage & ": " & CStr(Err.Number) & " - " & Err.Description
SmokeCleanup:
    On Error Resume Next
    RestoreCleanupSuiteTransientState
    SmokeCloseForm panel
    If Not otherDocument Is Nothing Then otherDocument.Close SaveChanges:=wdDoNotSaveChanges
    If Not previewDocument Is Nothing Then previewDocument.Close SaveChanges:=wdDoNotSaveChanges
    If Not originalDocument Is Nothing Then originalDocument.Activate
    On Error GoTo 0
End Function

Public Function RunUnicodeVbaSmokeCheck() As String
    Dim tool As Object
    On Error GoTo Failed
    Set tool = VBA.UserForms.Add("frmUnicodeCleanup")
    RunUnicodeVbaSmokeCheck = tool.SmokeUnicodeVba()
    SmokeCloseForm tool
    Exit Function
Failed:
    RunUnicodeVbaSmokeCheck = "FAIL|Unicode VBA|" & Err.Description
    SmokeCloseForm tool
End Function

Public Sub ShowPreviewReviewVisualProbe()
    Dim originalDocument As Document
    Dim probeDocument As Document
    Dim panel As Object
    Dim rows As Collection

    On Error GoTo ProbeCleanup
    If Documents.Count > 0 Then Set originalDocument = ActiveDocument
    Set probeDocument = Documents.Add
    probeDocument.Content.Text = _
        "Preview review-detail visual probe" & vbCr & _
        "Protected empty-cell marker example" & vbCr & _
        "Protected table-row marker example" & vbCr & _
        "Skipped unsupported structure example" & vbCr
    probeDocument.Activate

    BeginPreviewReviewCollection
    RegisterPreviewReviewFinding probeDocument.Paragraphs(2).Range.Words(1), _
        "Protected empty cell", "Required empty-cell marker; left unchanged."
    RegisterPreviewReviewFinding probeDocument.Paragraphs(3).Range.Words(1), _
        "Protected row marker", "Required table-row boundary; left unchanged."
    RegisterPreviewReviewFinding probeDocument.Paragraphs(4).Range.Words(1), _
        "Skipped structure", "CleanupSuite could not prove this structure safe to change."

    Set rows = NewPreviewSummaryRows()
    AddPreviewSummaryRow rows, "Protected blank markers", 3, True
    AddPreviewSummaryRow rows, "Document properties", 2, True
    Set panel = VBA.UserForms.Add("frmPreviewActions")
    panel.ConfigureSummary Nothing, "Review Details Visual Probe", rows
    panel.Show vbModal

ProbeCleanup:
    On Error Resume Next
    RestoreCleanupSuiteTransientState
    SmokeCloseForm panel
    If Not probeDocument Is Nothing Then probeDocument.Close SaveChanges:=wdDoNotSaveChanges
    If Not originalDocument Is Nothing Then originalDocument.Activate
    On Error GoTo 0
End Sub

Private Function SmokeAllToolForms() As String
    Dim tool As Object, formName As Variant, total As Long
    On Error GoTo Failed
    For Each formName In Array("frmUnicodeCleanup", "frmPunctuationCleanup", "frmSpacingCleanup", _
            "frmCapitalizationCleanup", "frmListCleanup", "frmParagraphCleanup", "frmDuplicateDetector", _
            "frmFontNormalizer", "frmTableCleaner", "frmBreakNormalizer", "frmDocumentTrim", _
            "frmFormattingStripper", "frmHyperlinkRemover", "frmSoftReturnConverter", "frmMetaDataSuite", _
            "frmFinalReview", "frmStyleCleanup", "frmFootnoteRemover", "frmHeaderFooterStandardizer", "frmObjectRemover")
        Set tool = VBA.UserForms.Add(CStr(formName))
        If formName = "frmMetaDataSuite" Then
            SmokeRequireControl tool, "cmdRefreshCurrent"
        Else
            SmokeRequireControl tool, "cmdPreview"
            SmokeRequireValue tool.Controls("cmdPreview").Visible, "Missing Preview action."
            SmokeRequireValue Not tool.Controls("cmdRun").Visible, "Apply exposed outside preview."
        End If
        SmokeCloseForm tool
        total = total + 1
    Next formName
    SmokeAllToolForms = SmokeResultLine("PASS", "Tool forms", CStr(total) & " forms initialized and closed.")
    Exit Function
Failed:
    SmokeAllToolForms = SmokeResultLine("FAIL", CStr(formName), Err.Description)
    SmokeCloseForm tool
End Function

Private Function SmokeStyleCleanupApplyCheck(ByVal repoRoot As String) As Variant
    Dim originalDocument As Document
    Dim smokeDocument As Document
    Dim toolForm As Object
    Dim paragraphItem As Paragraph
    Dim appliedStyle As Style
    Dim normalStyle As Style
    Dim variantStyle As Style
    Dim fixturePath As String
    Dim smokePath As String
    Dim oldReturnSetting As Boolean
    Dim originalVariantCount As Long
    Dim remainingVariantCount As Long
    Dim normalCount As Long
    On Error GoTo Fail

    oldReturnSetting = GetReturnToMainAfterApplySetting()
    fixturePath = repoRoot & "\Testing Files\TTF-19_StyleCleanup.docx"
    smokePath = Environ$("TEMP") & "\" & CreateObject("Scripting.FileSystemObject").GetTempName & ".docx"
    If Len(Dir$(fixturePath)) = 0 Then Err.Raise vbObjectError + 1410, "SmokeStyleCleanupApplyCheck", "Style Cleanup fixture is missing."
    FileCopy fixturePath, smokePath

    Set originalDocument = ActiveDocument
    Set smokeDocument = Documents.Open(smokePath, ReadOnly:=False, AddToRecentFiles:=False)
    smokeDocument.Activate
    SetReturnToMainAfterApplySetting False
    Set variantStyle = smokeDocument.Styles("Body Text 2")
    Set normalStyle = smokeDocument.Styles("Normal")

    For Each paragraphItem In smokeDocument.Paragraphs
        If InStr(1, paragraphItem.Range.Text, "Style variant remapping", vbTextCompare) > 0 Then
            Set appliedStyle = paragraphItem.Range.Style
            If StrComp(appliedStyle.NameLocal, variantStyle.NameLocal, vbTextCompare) = 0 Then
                originalVariantCount = originalVariantCount + 1
            End If
        End If
    Next paragraphItem
    SmokeRequireValue originalVariantCount = 1, "Style Cleanup fixture did not start with exactly one Body Text 2 paragraph."

    Set toolForm = VBA.UserForms.Add("frmStyleCleanup")
    toolForm.Controls("chkRemoveUnused").Value = False
    toolForm.Controls("chkRemapVariants").Value = True
    toolForm.RunAfterPreview
    For Each paragraphItem In smokeDocument.Paragraphs
        If InStr(1, paragraphItem.Range.Text, "Style variant remapping", vbTextCompare) > 0 Then
            Set appliedStyle = paragraphItem.Range.Style
            If StrComp(appliedStyle.NameLocal, normalStyle.NameLocal, vbTextCompare) = 0 Then
                normalCount = normalCount + 1
            ElseIf StrComp(appliedStyle.NameLocal, variantStyle.NameLocal, vbTextCompare) = 0 Then
                remainingVariantCount = remainingVariantCount + 1
            End If
        End If
    Next paragraphItem
    SmokeRequireValue remainingVariantCount = 0, "Style Cleanup left the fixture paragraph in Body Text 2."
    SmokeRequireValue normalCount = 2, "Style Cleanup did not leave both paired fixture paragraphs in Normal."

    SmokeStyleCleanupApplyCheck = SmokeResultLine("PASS", "Style Cleanup", "Variant style remapping completed on a temporary fixture without Find/ReplaceAll or a Word crash.")
    GoTo CleanUp

Fail:
    SmokeStyleCleanupApplyCheck = SmokeResultLine("FAIL", "Style Cleanup", Err.Description)
CleanUp:
    On Error Resume Next
    SetReturnToMainAfterApplySetting oldReturnSetting
    If Not toolForm Is Nothing Then Unload toolForm
    If Not smokeDocument Is Nothing Then smokeDocument.Close SaveChanges:=wdDoNotSaveChanges
    If Not originalDocument Is Nothing Then originalDocument.Activate
    Kill smokePath
    On Error GoTo 0
End Function

Private Function SmokeFormattingCleanerCheck() As Variant
    Dim toolForm As Object
    On Error GoTo Fail
    Set toolForm = VBA.UserForms.Add("frmFormattingStripper")
    SmokeRequireControl toolForm, "chkResetChar"
    SmokeRequireControl toolForm, "chkResetPara"
    SmokeFormattingCleanerCheck = SmokeResultLine("PASS", "Formatting Cleaner", "Formatting Cleaner opened with supported Word formatting APIs.")
    GoTo CleanUp
Fail:
    SmokeFormattingCleanerCheck = SmokeResultLine("FAIL", "Formatting Cleaner", Err.Description)
CleanUp:
    SmokeCloseForm toolForm
End Function

Private Function SmokeLauncherCheck() As Variant
    Dim launcher As Object
    On Error GoTo Fail

    Set launcher = VBA.UserForms.Add("frmCleanupSuiteLauncher")
    SmokeRequireControl launcher, "cmdDocTrim"
    SmokeRequireControl launcher, "cmdUnicode"
    SmokeRequireControl launcher, "chkReturnToMainAfterApply"
    SmokeRequireControl launcher, "chkReturnToMainAfterClose"
    SmokeRequireControl launcher, "chkAutoSave"
    SmokeRequireControl launcher, "lblAutoSaveWarning"
    SmokeRequireControl launcher, "chkUpdateChecks"
    SmokeRequireControl launcher, "cmdCheckUpdates"
    SmokeRequireValue Trim$(launcher.Controls("lblLauncherTitle").Caption) = "Cleanup Suite", "Launcher title did not initialize as expected."
    SmokeRequireValue launcher.Controls("chkAutoSave").Top < launcher.Controls("chkReturnToMainAfterApply").Top, "Auto-save should be the first global default."
    SmokeRequireValue launcher.Controls("lblAutoSaveWarning").Top > launcher.Controls("chkAutoSave").Top, "Auto-save warning should sit below its setting."
    SmokeRequireValue launcher.Controls("lblAutoSaveWarning").Top < launcher.Controls("chkReturnToMainAfterApply").Top, "Auto-save warning should not crowd the next setting."
    SmokeRequireValue launcher.Controls("chkUpdateChecks").Top > launcher.Controls("chkReturnToMainAfterClose").Top, "Update preference should follow the return settings."
    On Error Resume Next
    Dim obsoleteControl As Object
    Set obsoleteControl = launcher.Controls("chkShowCompletionReviewAfterApply")
    On Error GoTo Fail
    SmokeRequireValue obsoleteControl Is Nothing, "Obsolete completion-review setting is still present."

    SmokeLauncherCheck = SmokeResultLine("PASS", "Launcher", "frmCleanupSuiteLauncher opened and exposed its main controls.")
    GoTo CleanUp

Fail:
    SmokeLauncherCheck = SmokeResultLine("FAIL", "Launcher", Err.Description)
CleanUp:
    SmokeCloseForm launcher
End Function

Private Function SmokeDocumentTrimCheck() As Variant
    Dim toolForm As Object
    On Error GoTo Fail

    Set toolForm = VBA.UserForms.Add("frmDocumentTrim")
    SmokeRequireBlankCaption toolForm, "Document Trim"
    SmokeRequireControl toolForm, "cmdPreview"
    SmokeRequireControl toolForm, "cmdRun"
    SmokeRequireControl toolForm, "cmdReset"
    SmokeRequireValue toolForm.Controls("cmdRun").Visible = False, "Guided forms should not expose in-tool Apply."
    SmokeRequireValue toolForm.Controls("cmdReset").Visible = True, "Reset should remain available as a small utility."
    SmokeRequireValue toolForm.Controls("optScopeDocument").Visible = False, "Full-document-only tools should not show scope choices."
    SmokeRequireValue toolForm.Controls("optScopeSelection").Visible = False, "Full-document-only tools should not show selected-scope choices."

    SmokeDocumentTrimCheck = SmokeResultLine("PASS", "Document Trim", "The simplest guided form opened with Preview-only visible action flow.")
    GoTo CleanUp

Fail:
    SmokeDocumentTrimCheck = SmokeResultLine("FAIL", "Document Trim", Err.Description)
CleanUp:
    SmokeCloseForm toolForm
End Function

Private Function SmokeUnicodeCheck() As Variant
    Dim toolForm As Object
    On Error GoTo Fail

    Set toolForm = VBA.UserForms.Add("frmUnicodeCleanup")
    SmokeRequireBlankCaption toolForm, "Invisible Unicode Cleaner"
    SmokeRequireControl toolForm, "optCustom"
    SmokeRequireControl toolForm, "chkNBSP"
    SmokeRequireControl toolForm, "chkZWSP"
    SmokeRequireValue Not SmokeGuidedDividerVisible(toolForm), "Custom divider should be hidden before Custom mode is selected."

    toolForm.Controls("optCustom").Value = True
    LayoutCleanupToolForm toolForm
    SmokeRequireValue SmokeGuidedDividerVisible(toolForm), "Custom divider did not appear after selecting Custom mode."

    toolForm.Controls("optAll").Value = True
    LayoutCleanupToolForm toolForm
    SmokeRequireValue Not SmokeGuidedDividerVisible(toolForm), "Custom divider did not disappear after leaving Custom mode."

    SmokeUnicodeCheck = SmokeResultLine("PASS", "Invisible Unicode Cleaner", "Custom-mode divider and shared guided layout toggled correctly.")
    GoTo CleanUp

Fail:
    SmokeUnicodeCheck = SmokeResultLine("FAIL", "Invisible Unicode Cleaner", Err.Description)
CleanUp:
    SmokeCloseForm toolForm
End Function

Private Function SmokeCapitalizationCheck() As Variant
    Dim toolForm As Object
    Dim numberedHeading As Variant
    Dim repairedHeading As String
    On Error GoTo Fail

    Set toolForm = VBA.UserForms.Add("frmCapitalizationCleanup")
    SmokeRequireBlankCaption toolForm, "Capitalization Fixer"
    SmokeRequireControl toolForm, "optAll"
    SmokeRequireControl toolForm, "optCustom"
    SmokeRequireControl toolForm, "chkSmartSentences"
    SmokeRequireControl toolForm, "chkHeadingParentheses"
    SmokeRequireControl toolForm, "cmdEditExceptions"
    SmokeRequireValue Trim$(toolForm.Controls("optAll").Caption) = "Recommended repair", "Capitalization Fixer did not keep the expected Recommended repair label."
    SmokeRequireValue Trim$(toolForm.Controls("optCustom").Caption) = "Custom repair", "Capitalization Fixer did not keep the expected Custom repair label."
    SmokeRequireValue Trim$(toolForm.Controls("chkHeadingParentheses").Caption) = "Also title-case words inside parentheses", "Capitalization Fixer did not keep the subordinate parenthetical-heading label."
    SmokeRequireValue Not CBool(toolForm.Controls("chkHeadingParentheses").Value), "Capitalization parenthetical heading repair must default to off."
    SmokeRequireValue Trim$(toolForm.Controls("cmdEditExceptions").Caption) = "Edit custom exceptions", "Capitalization Fixer did not keep the custom-exceptions action."

    For Each numberedHeading In Array( _
        "1. The Problem of Evil (Logical + Evidential)", _
        "2. The Problem of Divine Hiddenness", _
        "3. Naturalism Explains Everything Without God", _
        "4. The Incoherence of God (Omnipotence, Omniscience, etc.)", _
        "5. The Success of Evolutionary Biology", _
        "6. The Universe Looks Indifferent, Not Designed for Humans", _
        "7. The Problem of Miracles (Lack of Reliable Evidence)", _
        "8. The Problem of Multiple Religions", _
        "9. The Argument from Nonbelief Across History", _
        "10. The Burden of Proof / Lack of Empirical Evidence")
        repairedHeading = CStr(toolForm.SmokeSmartRepairText(CStr(numberedHeading)))
        SmokeRequireValue repairedHeading = CStr(numberedHeading), _
            "Capitalization Fixer changed a correctly capitalized numbered heading from [" & CStr(numberedHeading) & "] to [" & repairedHeading & "]"
    Next numberedHeading

    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText(ChrW$(8226) & " the origin of species")) = ChrW$(8226) & " The origin of species", _
        "Capitalization Fixer did not repair a lowercase sentence start after a bullet."

    Dim nasaOCRBlock As String
    nasaOCRBlock = _
        "CORVALLIS, OR" & Chr$(11) & _
        "PRECISION MEASUREMENTS AND INSTRUMENTS CORPORATION" & Chr$(11) & _
        "MARIPOSA, CA" & Chr$(11) & _
        "NORTHROP GRUMMAN (FORMERLY ORBITAL ATK)" & Chr$(11) & _
        "NASA'S GLENN RESEARCH CENTER" & Chr$(11) & _
        "UNIVERSITY OF CALIFORNIA, DAVIS"
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText(nasaOCRBlock)) = nasaOCRBlock, _
        "Capitalization Fixer partially title-cased a predominantly uppercase multiline OCR block."

    Dim nasaOCRContinuousBlock As String
    nasaOCRContinuousBlock = Replace(nasaOCRBlock & nasaOCRBlock, Chr$(11), "")
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText(nasaOCRContinuousBlock)) = nasaOCRContinuousBlock, _
        "Capitalization Fixer partially title-cased a long continuous uppercase OCR paragraph."

    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText("Visit JW.Org, Example.COM, and Anything.BLAH.")) = _
        "Visit JW.org, Example.com, and Anything.blah.", _
        "Capitalization Fixer did not keep dot-attached website/domain segments lowercase."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText("Initials A.B., P.O.Box, and path Example.COM/MyPath stay readable.")) = _
        "Initials A.B., P.O.Box, and path Example.com/MyPath stay readable.", _
        "Capitalization Fixer changed initials or a case-sensitive path while repairing a domain."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingText("Resources at JW.Org and Example.COM")) = _
        "Resources at JW.org and Example.com", _
        "Capitalization Fixer changed a domain incorrectly inside a heading-style paragraph."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText("Copy.AI and Example.COM")) = _
        "Copy.ai and Example.com", _
        "Capitalization Fixer restored a protected acronym inside a lowercase dotted identifier."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairTableText("Voice-Based Virtual Assistant", True)) = _
        "Voice-Based Virtual Assistant", _
        "Capitalization Fixer changed a valid title-cased hyphen compound inside a table."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairTableText("Research / Real-Time Knowledge", True)) = _
        "Research / Real-Time Knowledge", _
        "Capitalization Fixer changed a second valid title-cased hyphen compound inside a table."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairTableText("IBM watsonx", True)) = _
        "IBM watsonx", _
        "Capitalization Fixer changed a protected mixed-case product name inside a table."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairTableText("SAP HANA Cloud", True)) = _
        "SAP HANA Cloud", _
        "Capitalization Fixer changed protected acronyms inside a table."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingText("YEAR 1 " & ChrW$(8212) & " Foundations & Core Technical Skills")) = _
        "YEAR 1 " & ChrW$(8212) & " Foundations & Core Technical Skills", _
        "Capitalization Fixer changed an uppercase numbered heading label."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingText("Quarter 3 " & ChrW$(8212) & " Data Visualization & BI Tools")) = _
        "Quarter 3 " & ChrW$(8212) & " Data Visualization & BI Tools", _
        "Capitalization Fixer changed the protected BI acronym in a heading."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairListText("Power BI Essentials", True)) = _
        "Power BI Essentials", _
        "Capitalization Fixer treated a list item as a heading."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairListText("Build 2" & ChrW$(8211) & "3 ML portfolio projects", True)) = _
        "Build 2" & ChrW$(8211) & "3 ML portfolio projects", _
        "Capitalization Fixer title-cased words inside a technical list item."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairListText("Apply to 50" & ChrW$(8211) & "100 roles")) = _
        "Apply to 50" & ChrW$(8211) & "100 roles", _
        "Capitalization Fixer changed a word after a numeric range."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairListText("12" & ChrW$(8211) & "20 portfolio projects")) = _
        "12" & ChrW$(8211) & "20 portfolio projects", _
        "Capitalization Fixer capitalized a fragment after a leading numeric range."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairListText("3 capstone projects")) = _
        "3 capstone projects", _
        "Capitalization Fixer capitalized a fragment after a leading number."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairListText("Mastery of Python, SQL, ML, DL, Big Data, Cloud")) = _
        "Mastery of Python, SQL, ML, DL, Big Data, Cloud", _
        "Capitalization Fixer changed an expanded technical acronym."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairContinuationText("develop a portfolio of real-world projects,")) = _
        "develop a portfolio of real-world projects,", _
        "Capitalization Fixer capitalized a lowercase continuation after a comma."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairContinuationText("and achieve career readiness over three years.")) = _
        "and achieve career readiness over three years.", _
        "Capitalization Fixer capitalized a conjunction continuing the preceding paragraph."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingText("Divine Hiddenness (weakened)")) = _
        "Divine Hiddenness (weakened)", _
        "Capitalization Fixer changed parenthetical wording while the subordinate option was off."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingParenthesesText("Consciousness (the Hard Problem)")) = _
        "Consciousness (The Hard Problem)", _
        "Capitalization Fixer did not title-case an opted-in parenthetical heading segment."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingParenthesesText("Heading (outer words (inner words))")) = _
        "Heading (Outer Words (Inner Words))", _
        "Capitalization Fixer did not safely title-case nested balanced parentheses."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingParenthesesText("Heading (first note) and (second note)")) = _
        "Heading (First Note) and (Second Note)", _
        "Capitalization Fixer did not safely title-case multiple balanced parenthetical groups."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingParenthesesText("Kalam Cosmological Argument (a specific version of #1)")) = _
        "Kalam Cosmological Argument (A Specific Version of #1)", _
        "Capitalization Fixer capitalized a minor word before a trailing numeric reference."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingParenthesesText("The Incoherence of God (Omnipotence, Omniscience, etc.)")) = _
        "The Incoherence of God (Omnipotence, Omniscience, etc.)", _
        "Capitalization Fixer capitalized lowercase etc. in a heading segment."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingParenthesesText("Teleological / Design in Nature (Biology, DNA)")) = _
        "Teleological / Design in Nature (Biology, DNA)", _
        "Capitalization Fixer changed the protected DNA acronym inside a heading segment."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingText("God's Attributes and Satan's Rulership")) = _
        "God's Attributes and Satan's Rulership", _
        "Capitalization Fixer capitalized a straight-apostrophe possessive suffix."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingText("God" & ChrW$(8217) & "s Attributes and JW.org" & ChrW$(8217) & "s Framework")) = _
        "God" & ChrW$(8217) & "s Attributes and JW.org" & ChrW$(8217) & "s Framework", _
        "Capitalization Fixer capitalized a curly-apostrophe possessive suffix."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText("""quoted sentence."" next sentence.")) = _
        """Quoted sentence."" Next sentence.", _
        "Capitalization Fixer did not recognize straight double quotes at sentence boundaries."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText(ChrW$(&H201C) & "quoted sentence." & ChrW$(&H201D) & " next sentence.")) = _
        ChrW$(&H201C) & "Quoted sentence." & ChrW$(&H201D) & " Next sentence.", _
        "Capitalization Fixer did not recognize Word smart double quotes at sentence boundaries."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText("He said,""quoted words.""")) = _
        "He said,""Quoted words.""", _
        "Capitalization Fixer did not recognize a direct quotation after a comma and straight double quote."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText("He said,'quoted words.'")) = _
        "He said,'Quoted words.'", _
        "Capitalization Fixer did not recognize a direct quotation after a comma and straight single quote."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText("He said," & ChrW$(&H201C) & "quoted words." & ChrW$(&H201D))) = _
        "He said," & ChrW$(&H201C) & "Quoted words." & ChrW$(&H201D), _
        "Capitalization Fixer did not recognize a direct quotation after a comma and smart double quote."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText("He said," & ChrW$(&H2018) & "quoted words." & ChrW$(&H2019))) = _
        "He said," & ChrW$(&H2018) & "Quoted words." & ChrW$(&H2019), _
        "Capitalization Fixer did not recognize a direct quotation after a comma and smart single quote."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText("DNA carries genetic information.")) = _
        "DNA carries genetic information.", _
        "Capitalization Fixer changed the protected DNA acronym in ordinary text."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText("DNA, RNA, mRNA, ATP, MRI, PDF, and XLSX remain protected.")) = _
        "DNA, RNA, mRNA, ATP, MRI, PDF, and XLSX remain protected.", _
        "Capitalization Fixer changed an expanded built-in acronym."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText("OpenAI uses GitLab, PowerShell, and macOS.")) = _
        "OpenAI uses GitLab, PowerShell, and macOS.", _
        "Capitalization Fixer changed an expanded protected mixed-case term."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText("IBM uses SAP HANA, ML, LLM, NLP, ETL, and MLOps.")) = _
        "IBM uses SAP HANA, ML, LLM, NLP, ETL, and MLOps.", _
        "Capitalization Fixer changed an expanded AI or software acronym."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingText("TensorFlow, AutoML, DataRobot, and GenAI Tools")) = _
        "TensorFlow, AutoML, DataRobot, and GenAI Tools", _
        "Capitalization Fixer changed an expanded protected AI brand."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingText("Developer-Centered AI and Voice-Based Tools")) = _
        "Developer-Centered AI and Voice-Based Tools", _
        "Capitalization Fixer changed a valid hyphenated title-case heading."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText("Meet at Main Ave. near the park.")) = _
        "Meet at Main Ave. near the park.", _
        "Capitalization Fixer treated an expanded abbreviation as a sentence ending."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingText("What is Love? 1 Cor 13:4-8")) = _
        "What is love? 1 Cor 13:4-8", _
        "Capitalization Fixer treated a cited question as a title instead of sentence case."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingText("What should we hate? Prov 6:16-19")) = _
        "What should we hate? Prov 6:16-19", _
        "Capitalization Fixer title-cased a second cited question."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingText("Do you love Jehovah?")) = _
        "Do you love Jehovah?", _
        "Capitalization Fixer lowercased a protected proper term in a question."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingText("Do you pray often to Him?")) = _
        "Do you pray often to Him?", _
        "Capitalization Fixer lowercased a short devotional pronoun in a question."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingText("What do you believe is ""The Truth""?")) = _
        "What do you believe is ""The Truth""?", _
        "Capitalization Fixer changed a quoted name or concept inside a question."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingText("Have you read Jehovah's Witnesses' publications?")) = _
        "Have you read Jehovah's Witnesses' publications?", _
        "Capitalization Fixer changed the protected Jehovah's Witnesses name."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText("(i.e., Answering)")) = _
        "(i.e., Answering)", _
        "Capitalization Fixer capitalized the intrinsically lowercase i.e. abbreviation."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText("What makes it true? (w26 Jan. p.27 par.1)")) = _
        "What makes it true? (w26 Jan. p.27 par.1)", _
        "Capitalization Fixer changed a recognizable publication reference after a question."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText("Until that time, you both MUST agree to always endeavor to NEVER COMPROMISE THAT GOAL by developing a strong bond.")) = _
        "Until that time, you both MUST agree to always endeavor to NEVER COMPROMISE THAT GOAL by developing a strong bond.", _
        "Capitalization Fixer changed a long word inside an intentional all-caps emphasis run."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText("When danger has begun, STOP IT IMMEDIATELY!")) = _
        "When danger has begun, STOP IT IMMEDIATELY!", _
        "Capitalization Fixer changed a long word beside short all-caps emphasis."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairHeadingText("Heading (unfinished words")) = _
        "Heading (unfinished words", _
        "Capitalization Fixer changed unmatched parenthetical wording."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairWithoutHeadingsText("MOST RESILIENT ARGUMENTS FOR GOD")) = _
        "MOST RESILIENT ARGUMENTS FOR GOD", _
        "Capitalization Fixer partially normalized an all-caps heading while heading repair was off."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairWithoutHeadingsText("This sentence has EXCESSIVELY loud text.")) = _
        "This sentence has Excessively loud text.", _
        "Capitalization Fixer stopped ordinary non-heading all-caps repair when heading repair was off."
    SmokeRequireValue CStr(toolForm.SmokeSmartRepairText("THE FINAL SHORTLIST: The Most Resilient Arguments Overall")) = _
        "The Final Shortlist: The Most Resilient Arguments Overall", _
        "Capitalization Fixer did not recognize a heading with a mixed all-caps and title-case pattern."
    SmokeRequireValue CStr(toolForm.SmokeFriendlyCapitalizationExceptions( _
        " MetaDataSuite ; CleanUpSuite ")) = "MetaDataSuite; CleanUpSuite", _
        "Capitalization custom exceptions did not keep the friendly semicolon list."

    toolForm.Controls("optAll").Value = False
    toolForm.Controls("optCustom").Value = True
    LayoutCleanupToolForm toolForm
    SmokeRequireValue toolForm.Controls("chkSentence").Top = toolForm.Controls("chkTitle").Top, _
        "Capitalization Custom row 1 is not aligned as two columns."
    SmokeRequireValue toolForm.Controls("chkUpper").Top = toolForm.Controls("chkLower").Top, _
        "Capitalization Custom row 2 is not aligned as two columns."
    SmokeRequireValue toolForm.Controls("chkSmartSentences").Top = toolForm.Controls("chkHeadingParentheses").Top, _
        "Capitalization Custom row 3 is not aligned as two columns."
    SmokeRequireValue toolForm.Controls("chkTitle").Left > toolForm.Controls("chkSentence").Left And _
                      toolForm.Controls("chkLower").Left > toolForm.Controls("chkUpper").Left And _
                      toolForm.Controls("chkHeadingParentheses").Left > toolForm.Controls("chkSmartSentences").Left, _
        "Capitalization Custom choices are not arranged in two columns."

    SmokeCapitalizationCheck = SmokeResultLine("PASS", "Capitalization Fixer", "Questions, references, abbreviations, acronyms, mixed-case brands, table text, hyphenated headings, emphasis, quotes, and lowercase dotted identifiers passed.")
    GoTo CleanUp

Fail:
    SmokeCapitalizationCheck = SmokeResultLine("FAIL", "Capitalization Fixer", Err.Description)
CleanUp:
    SmokeCloseForm toolForm
End Function

Private Function SmokeHeaderFooterCheck() As Variant
    Dim toolForm As Object
    On Error GoTo Fail

    Set toolForm = VBA.UserForms.Add("frmHeaderFooterStandardizer")
    SmokeRequireBlankCaption toolForm, "Header / Footer Standardizer"
    SmokeRequireControl toolForm, "optStandardize"
    SmokeRequireControl toolForm, "optClearAll"
    SmokeRequireControl toolForm, "chkBreakLinks"
    SmokeRequireControl toolForm, "chkAlignment"
    SmokeRequireValue Trim$(toolForm.Controls("chkBreakLinks").Caption) = "Unlink sections (set each independently)", "Header / Footer Standardizer lost the unlink-sections caption."

    SmokeHeaderFooterCheck = SmokeResultLine("PASS", "Header / Footer Standardizer", "Special-case layout form opened with its alignment and unlink controls intact.")
    GoTo CleanUp

Fail:
    SmokeHeaderFooterCheck = SmokeResultLine("FAIL", "Header / Footer Standardizer", Err.Description)
CleanUp:
    SmokeCloseForm toolForm
End Function

Private Function SmokeRiskControlsCheck() As Variant
    Dim objectForm As Object
    Dim headerForm As Object
    On Error GoTo Fail

    Set objectForm = VBA.UserForms.Add("frmObjectRemover")
    SmokeRequireBlankCaption objectForm, "Object Remover"
    SmokeRequireControl objectForm, "cmdRiskPlacementObjectTables"
    SmokeRequireControl objectForm, "cmdRiskPlacementObjectPictures"
    SmokeRequireValue objectForm.Controls("cmdRun").Visible = False, "Object Remover should not expose in-tool Apply."
    SmokeRequireValue objectForm.Controls("cmdRiskPlacementObjectTables").Visible = True, "Object Remover table risk control should be visible."

    Set headerForm = VBA.UserForms.Add("frmHeaderFooterStandardizer")
    SmokeRequireBlankCaption headerForm, "Header / Footer Standardizer"
    SmokeRequireControl headerForm, "cmdRiskPlacementHeaderFooterClear"
    SmokeRequireControl headerForm, "cmdRiskPlacementHeaderFooterBreakLinks"
    SmokeRequireValue headerForm.Controls("cmdRun").Visible = False, "Header / Footer Standardizer should not expose in-tool Apply."
    SmokeRequireValue headerForm.Controls("cmdRiskPlacementHeaderFooterClear").Visible = True, "Header / Footer clear risk control should be visible."

    SmokeRiskControlsCheck = SmokeResultLine("PASS", "Risk Controls", "Shared risk dispatcher shows high-impact risk controls without exposing in-tool Apply.")
    GoTo CleanUp

Fail:
    SmokeRiskControlsCheck = SmokeResultLine("FAIL", "Risk Controls", Err.Description)
CleanUp:
    SmokeCloseForm objectForm
    SmokeCloseForm headerForm
End Function

Private Function SmokePreviewFlowCheck(ByVal repoRoot As String) As String
    Dim toolForm As Object
    Dim panel As Object
    Dim flowRows As Collection
    On Error GoTo Fail

    Set toolForm = VBA.UserForms.Add("frmDocumentTrim")
    Set flowRows = NewPreviewSummaryRows()
    AddPreviewSummaryRow flowRows, "Trailing empty paragraphs", 3
    Set panel = VBA.UserForms.Add("frmPreviewActions")
    panel.ConfigureSummary toolForm, "Document Trim", flowRows

    SmokeRequireValue Trim$(panel.Caption) = "", "Preview panel title bar should be blank."
    SmokeRequireValue Trim$(panel.Controls("cmdApply").Caption) = "Apply", "Preview panel Apply button label changed."
    SmokeRequireValue Trim$(panel.Controls("cmdClear").Caption) = "Reconfigure", "Preview panel Reconfigure button label changed."
    SmokeRequireValue Left$(Trim$(panel.Controls("cmdPreview").Caption), 10) = "Preview is", "Preview panel toggle label was not initialized."
    SmokeRequireValue panel.Controls("lblSummaryItem0").Caption = "Trailing empty paragraphs", "Preview panel did not render the configured summary row."

    SmokePreviewFlowCheck = SmokeResultLine("PASS", "Preview Flow", "Document Trim preview panel configured with Apply, Reconfigure, Preview, and summary controls.")
    GoTo CleanUp

Fail:
    SmokePreviewFlowCheck = SmokeResultLine("FAIL", "Preview Flow", Err.Description)
CleanUp:
    On Error Resume Next
    If Not panel Is Nothing Then
        panel.Hide
        Unload panel
    End If
    Set gPreviewActionPanel = Nothing
    SmokeCloseForm toolForm
    On Error GoTo 0
End Function

Private Function SmokePreviewSummaryTableCheck(ByVal repoRoot As String) As Variant
    Dim toolForm As Object
    Dim panel As Object
    Dim flowRows As Collection
    Dim wideRows As Collection
    On Error GoTo Fail

    Set toolForm = VBA.UserForms.Add("frmDocumentTrim")
    Set flowRows = NewPreviewSummaryRows()
    AddPreviewSummaryRow flowRows, "Trailing empty paragraphs", 3
    Set panel = VBA.UserForms.Add("frmPreviewActions")
    panel.ConfigureSummary toolForm, "Document Trim", flowRows
    SmokeRequireValue panel.Controls("lblSummaryHeaderItem").Caption = "Item", "Preview summary Item header missing."
    SmokeRequireValue panel.Controls("lblSummaryHeaderCount").Caption = "#", "Preview summary # header missing."
    SmokeRequireValue panel.Controls("lblSummaryItem0").Caption = "Trailing empty paragraphs", "Preview summary first row item was not rendered."
    SmokeRequireSummaryRowFits panel, "lblSummaryItem0"

    panel.Hide
    Unload panel
    Set panel = Nothing
    Set gPreviewActionPanel = Nothing

    Set wideRows = NewPreviewSummaryRows()
    AddPreviewSummaryRow wideRows, "Pictures", 0, True
    AddPreviewSummaryRow wideRows, "Text boxes", 0, True
    AddPreviewSummaryRow wideRows, "Frames", 0, True
    AddPreviewSummaryRow wideRows, "Horizontal lines", 0, True
    AddPreviewSummaryRow wideRows, "Form controls", 0, True
    AddPreviewSummaryRow wideRows, "Hidden text", 0, True
    AddPreviewSummaryRow wideRows, "Tables", 0, True
    Set panel = VBA.UserForms.Add("frmPreviewActions")
    panel.ConfigureSummary toolForm, "Object Remover", wideRows
    SmokeRequireValue panel.Controls("lblSummaryItem6").Caption = "Tables (unhighlighted)", "Preview summary unhighlighted suffix was not rendered."
    SmokeRequireSummaryRowFits panel, "lblSummaryItem6"

    SmokePreviewSummaryTableCheck = SmokeResultLine("PASS", "Preview Summary Table", "Preview panel rendered all fixed Item/# rows inside the visible form.")
    GoTo CleanUp

Fail:
    SmokePreviewSummaryTableCheck = SmokeResultLine("FAIL", "Preview Summary Table", Err.Description)
CleanUp:
    On Error Resume Next
    RemoveAllHighlighting ActiveDocument.Content
    If Not panel Is Nothing Then
        panel.Hide
        Unload panel
    End If
    Set gPreviewActionPanel = Nothing
    SmokeCloseForm toolForm
    On Error GoTo 0
End Function

Private Function SmokeCleanupTargetDocumentCheck() As Variant
    Dim originalDocument As Document
    Dim targetDocument As Document
    Dim otherDocument As Document
    Dim targetName As String

    On Error GoTo Fail
    If Documents.Count > 0 Then Set originalDocument = ActiveDocument

    Set targetDocument = Documents.Add
    targetDocument.Content.Text = "CleanupSuite target document" & vbCr
    targetDocument.Activate
    targetName = targetDocument.Name

    SmokeRequireValue CaptureCleanupTargetDocument(), _
        "CleanupSuite could not capture the document where it was started."
    SmokeRequireValue CleanupTargetDocumentIsActive(), _
        "The captured CleanupSuite document was not active immediately after capture."

    Set otherDocument = Documents.Add
    otherDocument.Content.Text = "Other open document" & vbCr
    otherDocument.Activate

    SmokeRequireValue Not CleanupTargetDocumentIsActive(), _
        "The two-document fixture did not switch away from the captured target."
    SmokeRequireValue CleanupTargetDocumentName() = targetName, _
        "CleanupSuite lost the captured target after another document became active."
    SmokeRequireValue ActivateCleanupTargetDocument(False), _
        "CleanupSuite could not reactivate the document where it was started."
    SmokeRequireValue ActiveDocument Is targetDocument, _
        "CleanupSuite reactivated the wrong document."
    SmokeRequireValue ActiveWindow.Document Is targetDocument, _
        "CleanupSuite reactivated the target document in the wrong Word window."

    SmokeCleanupTargetDocumentCheck = SmokeResultLine("PASS", "Document Targeting", _
        "CleanupSuite kept the launch document bound while another document was open and active.")
    GoTo CleanUp

Fail:
    SmokeCleanupTargetDocumentCheck = SmokeResultLine("FAIL", "Document Targeting", Err.Description)

CleanUp:
    On Error Resume Next
    ClearCleanupTargetDocument
    If Not otherDocument Is Nothing Then otherDocument.Close SaveChanges:=wdDoNotSaveChanges
    If Not targetDocument Is Nothing Then targetDocument.Close SaveChanges:=wdDoNotSaveChanges
    If Not originalDocument Is Nothing Then originalDocument.Activate
    On Error GoTo 0
End Function

Private Function SmokeParagraphHelpersCheck() As Variant
    Dim originalDocument As Document
    Dim testDocument As Document
    Dim normalParagraph As Paragraph
    Dim cellParagraph As Paragraph
    Dim scopeRange As Range
    Dim testTable As Table

    On Error GoTo Fail
    Set originalDocument = ActiveDocument
    Set testDocument = Documents.Add
    testDocument.Content.Text = "First body" & vbCr & "Second body" & vbCr
    Set normalParagraph = testDocument.Paragraphs(1)

    SmokeRequireValue ParagraphBodyText(normalParagraph) = "First body", "Paragraph body text included its paragraph marker."
    Set scopeRange = normalParagraph.Range.Duplicate
    SmokeRequireValue ParagraphContainedInRange(normalParagraph, scopeRange), "A paragraph was not contained in its own range."
    Set scopeRange = testDocument.Range(normalParagraph.Range.Start + 1, normalParagraph.Range.End - 1)
    SmokeRequireValue ParagraphOverlapsRange(normalParagraph, scopeRange), "A partial paragraph scope did not overlap its paragraph."
    SmokeRequireValue Not ParagraphContainedInRange(normalParagraph, scopeRange), "A partial paragraph scope was treated as containing the whole paragraph."

    ReplaceParagraphBodyText normalParagraph, "Changed body"
    SmokeRequireValue ParagraphBodyText(normalParagraph) = "Changed body", "Paragraph body replacement did not replace the visible text."
    SmokeRequireValue Right$(normalParagraph.Range.Text, 1) = vbCr, "Paragraph body replacement removed the paragraph marker."

    Set testTable = testDocument.Tables.Add(testDocument.Range(testDocument.Content.End - 1, testDocument.Content.End - 1), 1, 1)
    testTable.Cell(1, 1).Range.Text = "Cell body"
    Set cellParagraph = testTable.Cell(1, 1).Range.Paragraphs(1)
    SmokeRequireValue ParagraphBodyText(cellParagraph) = "Cell body", "Table-cell body text included its cell markers."
    ReplaceParagraphBodyText cellParagraph, "Changed cell"
    SmokeRequireValue ParagraphBodyText(cellParagraph) = "Changed cell", "Table-cell body replacement did not replace the visible text."
    SmokeRequireValue Right$(cellParagraph.Range.Text, 2) = vbCr & Chr$(7), "Table-cell body replacement removed a cell marker."
    Set scopeRange = cellParagraph.Range.Duplicate
    SmokeRequireValue Not ParagraphOverlapsRangeOutsideTable(cellParagraph, scopeRange), "The outside-table scope helper accepted a table paragraph."

    SmokeParagraphHelpersCheck = SmokeResultLine("PASS", "Paragraph Helpers", "Shared paragraph body and scope helpers preserved paragraph and table-cell markers.")
    GoTo CleanUp

Fail:
    SmokeParagraphHelpersCheck = SmokeResultLine("FAIL", "Paragraph Helpers", Err.Description)
CleanUp:
    On Error Resume Next
    If Not testDocument Is Nothing Then testDocument.Close SaveChanges:=wdDoNotSaveChanges
    If Not originalDocument Is Nothing Then originalDocument.Activate
    On Error GoTo 0
End Function

Private Function SmokeStructuralSafetyCheck() As Variant
    Dim originalDocument As Document
    Dim testDocument As Document
    Dim bodyStarts As Collection
    Dim testTable As Table
    Dim mergedTable As Table
    Dim nestedTable As Table
    Dim insertRange As Range
    Dim protectedCells As Long
    Dim protectedRows As Long
    Dim protectedFinal As Long
    Dim skippedStructures As Long
    Dim removableStart As Long

    On Error GoTo Fail
    Set originalDocument = ActiveDocument
    Set testDocument = Documents.Add
    testDocument.Content.Text = "Body anchor" & vbCr & vbCr & vbCr & "Body tail" & vbCr

    SmokeRequireValue ClassifyCleanupBlankParagraph(testDocument.Paragraphs(2)) = cbpkRemovableBody, _
                      "The first body blank was not classified as removable."
    SmokeRequireValue ClassifyCleanupBlankParagraph(testDocument.Paragraphs(3)) = cbpkRemovableBody, _
                      "The second body blank was not classified as removable."
    SmokeRequireValue ClassifyCleanupBlankParagraph(testDocument.Paragraphs(testDocument.Paragraphs.Count)) = cbpkProtectedFinalDocument, _
                      "The final document paragraph was not protected."

    removableStart = testDocument.Paragraphs(3).Range.Start
    Set bodyStarts = CollectCollapsibleBlankParagraphStarts(testDocument.Content, False, protectedCells, protectedRows, protectedFinal, skippedStructures)
    SmokeRequireValue bodyStarts.Count = 1, "The body blank collector did not preserve one separator."
    SmokeRequireValue CLng(bodyStarts(1)) = removableStart, "The body blank collector selected the wrong paragraph."
    SmokeRequireValue RemoveCleanupBlankParagraphAtStart(testDocument, removableStart, cbpkRemovableBody), _
                      "The revalidated body blank could not be removed."

    Set insertRange = testDocument.Range(testDocument.Content.End - 1, testDocument.Content.End - 1)
    Set testTable = testDocument.Tables.Add(insertRange, 2, 2)
    testTable.Cell(1, 1).Range.Text = "Keep A"
    testTable.Cell(1, 2).Range.Text = "Keep B"
    SmokeRequireValue CleanupTableStructureIsSupported(testTable), "A uniform unnested table was rejected."
    SmokeRequireValue Not CleanupTableRowHasMeaningfulContent(testTable.Rows(2)), "An empty table row was treated as populated."
    testTable.Cell(2, 1).Range.InsertBefore Chr$(160)
    SmokeRequireValue CleanupTableRowHasMeaningfulContent(testTable.Rows(2)), "A non-breaking-space cell was treated as empty."

    Set insertRange = testTable.Cell(2, 2).Range.Duplicate
    insertRange.End = insertRange.End - 1
    insertRange.Collapse wdCollapseEnd
    Set nestedTable = testDocument.Tables.Add(insertRange, 1, 1)
    nestedTable.Cell(1, 1).Range.Text = "Nested content"
    SmokeRequireValue CleanupCellHasMeaningfulContent(testTable.Cell(2, 2)), "A cell containing a nested table was treated as empty."
    SmokeRequireValue Not CleanupTableStructureIsSupported(testTable), "A table containing a nested table was accepted."

    Set insertRange = testDocument.Range(testDocument.Content.End - 1, testDocument.Content.End - 1)
    Set mergedTable = testDocument.Tables.Add(insertRange, 2, 2)
    mergedTable.Cell(1, 1).Merge MergeTo:=mergedTable.Cell(1, 2)
    SmokeRequireValue Not CleanupTableStructureIsSupported(mergedTable), "A nonuniform merged table was accepted."

    SmokeStructuralSafetyCheck = SmokeResultLine("PASS", "Structural Safety", "Blank classification, revalidation, final-marker protection, NBSP protection, and nested/merged table guards passed in Word.")
    GoTo CleanUp

Fail:
    SmokeStructuralSafetyCheck = SmokeResultLine("FAIL", "Structural Safety", Err.Description)
CleanUp:
    On Error Resume Next
    If Not testDocument Is Nothing Then testDocument.Close SaveChanges:=wdDoNotSaveChanges
    If Not originalDocument Is Nothing Then originalDocument.Activate
    On Error GoTo 0
End Function

Private Function SmokeRepoRoot() As Variant
    Dim hostPath As String
    hostPath = ThisDocument.Path
    If Right$(hostPath, Len("\Practice - Try CleanupSuite Here")) = "\Practice - Try CleanupSuite Here" Then
        SmokeRepoRoot = Left$(hostPath, Len(hostPath) - Len("\Practice - Try CleanupSuite Here"))
    Else
        SmokeRepoRoot = hostPath
    End If
End Function

Private Function JoinSmokeResults(ByVal results As Collection) As String
    Dim lineItem As Variant
    For Each lineItem In results
        If Len(JoinSmokeResults) > 0 Then JoinSmokeResults = JoinSmokeResults & vbCrLf
        JoinSmokeResults = JoinSmokeResults & CStr(lineItem)
    Next lineItem
End Function

Private Function SmokeResultLine(ByVal statusText As String, ByVal checkName As String, ByVal detailText As String) As String
    SmokeResultLine = statusText & "|" & checkName & "|" & detailText
End Function

Private Sub SmokeRequireControl(ByVal formObject As Object, ByVal controlName As String)
    Dim ctl As Object
    On Error Resume Next
    Set ctl = formObject.Controls(controlName)
    On Error GoTo 0
    If ctl Is Nothing Then
        Err.Raise vbObjectError + 1400, "SmokeRequireControl", "Missing control " & controlName & " on " & formObject.Name & "."
    End If
End Sub

Private Sub SmokeRequireBlankCaption(ByVal formObject As Object, ByVal friendlyName As String)
    SmokeRequireValue Trim$(formObject.Caption) = "", friendlyName & " should blank the native UserForm caption to avoid duplicate titles."
End Sub

Private Sub SmokeRequireValue(ByVal conditionHolds As Boolean, ByVal messageText As String)
    If Not conditionHolds Then
        Err.Raise vbObjectError + 1401, "SmokeRequireValue", messageText
    End If
End Sub

Private Sub SmokeRequireSummaryRowFits(ByVal panel As Object, ByVal controlName As String)
    Dim ctl As Object
    Set ctl = panel.Controls(controlName)
    SmokeRequireValue ctl.Top + ctl.Height <= panel.InsideHeight - 2, controlName & " extends below the visible preview panel area."
End Sub

Private Function SmokeGuidedDividerVisible(ByVal formObject As Object) As Boolean
    On Error Resume Next
    SmokeGuidedDividerVisible = formObject.Controls("lblGuidedDivider").Visible
    On Error GoTo 0
End Function

Private Sub SmokeCloseForm(ByRef formObject As Object)
    On Error Resume Next
    If Not formObject Is Nothing Then
        formObject.Hide
        Unload formObject
        Set formObject = Nothing
    End If
    On Error GoTo 0
End Sub

Private Sub SmokeTrace(ByVal messageText As String)
    On Error Resume Next
    Dim fileNum As Integer
    fileNum = FreeFile
    Open Environ$("TEMP") & "\CleanupSuite_alpha_smoke_trace.txt" For Append As #fileNum
    Print #fileNum, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " | " & messageText
    Close #fileNum
    On Error GoTo 0
End Sub
