from pathlib import Path
import unittest


ROOT = Path(__file__).resolve().parents[1]

RUN_FORMS = [
    "frmBreakNormalizer.bas",
    "frmCapitalizationCleanup.bas",
    "frmDocumentTrim.bas",
    "frmDuplicateDetector.bas",
    "frmFinalReview.bas",
    "frmFontNormalizer.bas",
    "frmFootnoteRemover.bas",
    "frmFormattingStripper.bas",
    "frmHeaderFooterStandardizer.bas",
    "frmHyperlinkRemover.bas",
    "frmListCleanup.bas",
    "frmMetadataScrubber.bas",
    "frmObjectRemover.bas",
    "frmParagraphCleanup.bas",
    "frmPunctuationCleanup.bas",
    "frmSoftReturnConverter.bas",
    "frmSpacingCleanup.bas",
    "frmStyleCleanup.bas",
    "frmTableCleaner.bas",
    "frmUnicodeCleanup.bas",
]


def read(relative_path: str) -> str:
    return (ROOT / relative_path).read_text(encoding="utf-8")


class MultiDocumentTargetingTests(unittest.TestCase):
    def test_launcher_captures_the_active_document_before_showing(self):
        launcher_module = read("src/modules/modCleanupLauncher.bas")
        launcher_form = read("src/forms/frmCleanupSuiteLauncher.bas")
        helpers = read("src/modules/modCleanupHelpers.bas")

        self.assertIn("If Not CaptureCleanupTargetDocument() Then", launcher_module)
        self.assertIn("Public Sub ShowCleanupSuiteLauncherForTarget()", launcher_module)
        self.assertIn("If Not ActivateCleanupTargetDocument() Then Exit Sub", launcher_module)
        self.assertIn("If Not ActivateCleanupTargetDocument() Then", launcher_form)
        self.assertIn(
            "If ShouldReturnToLauncherAfterToolSession() Then ShowCleanupSuiteLauncherForTarget",
            helpers,
        )

    def test_shared_target_binding_tracks_document_and_window_objects(self):
        helpers = read("src/modules/modCleanupHelpers.bas")

        for snippet in [
            "Private gCleanupTargetDocument As Document",
            "Private gCleanupTargetWindow As Window",
            "Public Function CaptureCleanupTargetDocument() As Boolean",
            "Set gCleanupTargetDocument = ActiveDocument",
            "Set gCleanupTargetWindow = ActiveWindow",
            "Public Function ActivateCleanupTargetDocument(",
            "If liveDocument Is gCleanupTargetDocument Then",
            "gCleanupTargetWindow.Activate",
            "gCleanupTargetDocument.Activate",
            "ActivateCleanupTargetDocument = (ActiveDocument Is gCleanupTargetDocument)",
            "Public Sub ClearCleanupTargetDocument()",
        ]:
            with self.subTest(snippet=snippet):
                self.assertIn(snippet, helpers)

    def test_every_standard_tool_reactivates_the_bound_document_before_using_active_document(self):
        for form_name in RUN_FORMS:
            source = read(f"src/forms/{form_name}")
            expected = (
                "Private Sub cmdRun_Click()\n"
                "    If Not ActivateCleanupTargetDocument() Then Exit Sub\n"
                "    If ActiveDocument.ProtectionType <> wdNoProtection Then"
            )
            with self.subTest(form=form_name):
                self.assertIn(expected, source)

    def test_word_runtime_smoke_covers_two_open_documents(self):
        smoke = read("src/modules/modAlphaSmokeRunner.bas")

        for snippet in [
            "Public Function RunCleanupTargetDocumentSmokeCheck() As String",
            "Private Function SmokeCleanupTargetDocumentCheck() As Variant",
            'targetDocument.Content.Text = "CleanupSuite target document"',
            'otherDocument.Content.Text = "Other open document"',
            "SmokeRequireValue Not CleanupTargetDocumentIsActive()",
            "SmokeRequireValue ActivateCleanupTargetDocument(False)",
            "SmokeRequireValue ActiveDocument Is targetDocument",
            '"PASS", "Document Targeting"',
        ]:
            with self.subTest(snippet=snippet):
                self.assertIn(snippet, smoke)


if __name__ == "__main__":
    unittest.main()
