Option Explicit
Public Function RunEditProbes(ByVal scratch As String) As String
    Dim cases As Variant, name As Variant, msg As String
    cases = Array("PunctuationCleanup", "SpacingCleanup", "ParagraphCleanup", "SoftReturnConverter", "DocumentTrim", _
        "DuplicateDetector", "FontNormalizer", "FormattingStripper", "HyperlinkRemover", "FootnoteRemover", _
        "HeaderFooterStandardizer", "TableCleaner", "ListCleanup", "BreakNormalizer", "FinalReview", "ObjectRemover")
    For Each name In cases
        msg = msg & CheckTool(CStr(name), scratch) & vbCrLf
    Next
    RunEditProbes = msg
End Function

Private Function CheckTool(ByVal name As String, ByVal scratch As String) As String
    Dim d As Document, f As Object, r As Range, t As Table, ok As Boolean, h As HeaderFooter
    Dim body As String, expected As String, log As Integer
    On Error GoTo Fail
    log = FreeFile
    Open scratch & "\progress.txt" For Append As #log
    Print #log, name
    Close #log
    Set d = Documents.Add
    d.Content.Text = "Alpha Beta"
    Set f = VBA.UserForms.Add("frm" & name)
    Select Case name
        Case "PunctuationCleanup"
            d.Content.Text = "One" & ChrW(&H2026) & "Two"
            expected = "One...Two"
        Case "SpacingCleanup"
            f.optDoubleSpaces.Value = True
            d.Content.Text = "Alpha   Beta"
            expected = "Alpha Beta"
        Case "ParagraphCleanup"
            f.optNormalizeSpacing.Value = True
            d.Content.ParagraphFormat.SpaceBefore = 24
        Case "SoftReturnConverter"
            d.Content.Text = "Alpha" & Chr(11) & "Beta"
            expected = "Alpha" & vbCr & "Beta"
        Case "DocumentTrim"
            d.Content.Text = "Alpha" & vbCr & vbCr & vbCr
            ' Remove extra blanks without consuming the protected final paragraph.
            expected = "Alpha" & vbCr
        Case "DuplicateDetector"
            d.Content.Text = "Alpha" & vbCr & "ALPHA" & vbCr & "Beta"
            expected = "Alpha" & vbCr & "Beta"
        Case "FontNormalizer"
            d.Content.Font.Size = 37
        Case "FormattingStripper"
            f.optEmphStrip.Value = True
            d.Content.Font.Bold = True
        Case "HyperlinkRemover"
            f.optRemoveLinks.Value = True
            d.Hyperlinks.Add d.Range(0,5), "https://example.org/"
        Case "FootnoteRemover"
            d.Footnotes.Add d.Range(5,5), , "sample"
        Case "HeaderFooterStandardizer"
            Set h = d.Sections(1).Headers(wdHeaderFooterPrimary)
            h.Range.Text = "Test header"
            f.optClearAll.Value = True
        Case "TableCleaner"
            Set t = d.Tables.Add(d.Range(0,0),2,2)
            t.TopPadding = 14
        Case "ListCleanup"
            d.Content.Text = "- Alpha" & vbCr & "- Beta"
        Case "BreakNormalizer"
            f.chkCollapsePageBreaks.Value = True
            d.Content.Text = "Alpha" & Chr(12) & Chr(12) & "Beta"
            expected = "Alpha" & Chr(12) & "Beta"
        Case "FinalReview"
            d.Comments.Add d.Range(0,5), "sample"
            f.chkComments.Value = True
        Case "ObjectRemover"
            f.chkTextBoxes.Value = True
            d.Shapes.AddTextbox msoTextOrientationHorizontal, 40, 40, 120, 32
    End Select
    d.SaveAs2 FileName:=scratch & "\" & name & ".docx", FileFormat:=wdFormatXMLDocument, AddToRecentFiles:=False
    d.Activate
    If Not CaptureCleanupTargetDocument() Then Err.Raise 5, , "target capture failed"
    f.RunAfterPreview
    body = d.Content.Text
    Select Case name
        Case "ParagraphCleanup": ok = d.Content.ParagraphFormat.SpaceBefore = 0
        Case "FontNormalizer": ok = d.Content.Font.Size <> 37
        Case "FormattingStripper": ok = d.Content.Font.Bold = False
        Case "HyperlinkRemover": ok = (d.Hyperlinks.Count = 0 And body = "Alpha Beta" & vbCr)
        Case "FootnoteRemover": ok = d.Footnotes.Count = 0
        Case "HeaderFooterStandardizer": ok = InStr(h.Range.Text, "Test header") = 0
        Case "TableCleaner": ok = (Abs(t.TopPadding - 2.88) < 0.1 And t.Rows.Count = 2)
        Case "ListCleanup": ok = (d.Paragraphs(1).Range.ListFormat.ListType <> wdListNoNumbering And InStr(body, "Alpha") > 0)
        Case "FinalReview": ok = d.Comments.Count = 0
        Case "ObjectRemover": ok = d.Shapes.Count = 0
        Case Else: ok = (body = expected & vbCr)
    End Select
    If Not ok Then Err.Raise 5, , "unexpected result " & Replace(body, vbCr, "|")
    CheckTool = "PASS|" & name
    GoTo Finish
Fail:
    CheckTool = "FAIL|" & name & "|" & Err.Description
Finish:
    On Error Resume Next
    ClearCleanupTargetDocument
    If Not f Is Nothing Then Unload f
    If Not d Is Nothing Then d.Close wdDoNotSaveChanges
End Function
