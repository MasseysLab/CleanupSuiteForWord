from hashlib import sha256
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]


def test_downloads_match_notes_and_practice():
    notes = (ROOT / "docs/Release_Notes_v0.9.4.md").read_text(encoding="utf-8")
    for name in ("release/CleanupSuiteForWord-Setup.exe", "release/CleanupSuite.dotm",
                 "documents/CleanupSuite_User_Manual_v0.9.4.pdf"):
        assert sha256((ROOT / name).read_bytes()).hexdigest() in notes
    for name in ("CleanupSuite.docm", "VBA_Cleanup_tool.txt"):
        assert (ROOT / name).read_bytes() == (ROOT / "Practice - Try CleanupSuite Here" / name).read_bytes()
    assert (ROOT / "documents/CleanupSuite_User_Manual.pdf").read_bytes() == (
        ROOT / "documents/CleanupSuite_User_Manual_v0.9.4.pdf").read_bytes()


def test_template_ribbon_and_vba_only_build():
    with ZipFile(ROOT / "release/CleanupSuite.dotm") as z, ZipFile(ROOT / "CleanupSuite.docm") as doc:
        assert not z.testzip() and not doc.testzip()
        assert z.read("word/vbaProject.bin") == doc.read("word/vbaProject.bin")
        assert b"MasseysLab" in z.read("docProps/core.xml")
        targets = [e.get("Target") for e in ET.fromstring(z.read("_rels/.rels"))
                   if e.get("Type", "").endswith("/ui/extensibility")]
        assert targets == ["customUI/customUI14.xml"]
        ribbon = z.read(targets[0])
        assert ribbon == (ROOT / "src/ribbon/ribbon.xml").read_bytes()
        buttons = ET.fromstring(ribbon).findall(".//{*}tab[@idMso='TabHome']/{*}group/{*}button")
        assert len(buttons) == 1 and buttons[0].get("label") == "CleanupSuite"
        launcher = (ROOT / "src/modules/modCleanupLauncher.bas").read_text(encoding="utf-8")
        assert f"Public Sub {buttons[0].get('onAction')}(ByVal control As Office.IRibbonControl)" in launcher
    assert "modHybrid" not in (ROOT / "VBA_Cleanup_tool.txt").read_text(encoding="utf-8")
