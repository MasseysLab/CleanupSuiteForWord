Option Explicit
Public Const SUITE_VERSION As String = "0.9.4"
Public gRibbon As Object   ' IRibbonUI -- stored for optional Invalidate calls
Public Sub CleanupSuiteOpenFromRibbon(ByVal control As Office.IRibbonControl)
    ShowCleanupSuiteLauncher
End Sub

Public Sub ShowCleanupSuiteLauncher()
    If Not CaptureCleanupTargetDocument() Then
        MsgBox "Open the document you want to clean before starting CleanupSuite.", vbInformation, "CleanupSuite"
        Exit Sub
    End If
    frmCleanupSuiteLauncher.Show
End Sub
Public Sub ShowCleanupSuiteLauncherForTarget()
    If Not ActivateCleanupTargetDocument() Then Exit Sub
    frmCleanupSuiteLauncher.Show
End Sub
Public Sub RibbonOnLoad(ribbon As Object)
    Set gRibbon = ribbon
End Sub
Public Sub AutoExec()
    If Environ$("CLEANUPSUITE_SUPPRESS_AUTOEXEC") = "1" Then Exit Sub
    ScheduleCleanupSuiteUpdateCheck
End Sub
Public Sub AutoOpen()
    ' Fires whenever any document is opened while this template is active.
    ' Detects an interrupted cleanup operation and warns the user.
    On Error Resume Next
    Dim cp As Object
    Set cp = ActiveDocument.CustomDocumentProperties("CleanupSuiteInProgress")
    If Not cp Is Nothing Then
        Dim toolName As String: toolName = cp.Value
        Dim msg As String
        msg = "A Cleanup Suite operation (" & toolName & ") on this document was interrupted unexpectedly." & vbCrLf & vbCrLf
        msg = msg & "The document may be in a partially modified state." & vbCrLf
        msg = msg & "If you saved a backup before running cleanup, compare it with this version." & vbCrLf & vbCrLf
        msg = msg & "Press Ctrl+Z to undo any unwanted changes."
        MsgBox msg, vbExclamation, "Cleanup Suite - Interrupted Operation"
        cp.Delete
    End If
    On Error GoTo 0
End Sub

Public Sub AutoClose()
    RestoreCleanupSuiteTransientState
End Sub

Public Sub AutoExit()
    RestoreCleanupSuiteTransientState
End Sub
