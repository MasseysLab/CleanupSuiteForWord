## CleanupSuite for Word 0.9.4 Stable | Final VBA-only release

**[Download Setup for Windows](https://github.com/MasseysLab/CleanupSuiteForWord/releases/download/v0.9.4/CleanupSuiteForWord-Setup.exe)** · [PDF manual](https://github.com/MasseysLab/CleanupSuiteForWord/releases/download/v0.9.4/CleanupSuite_User_Manual_v0.9.4.pdf)

For Microsoft Word desktop on Windows. Choose Setup or the manual template, not both. No separate analysis engine or VBA import is needed. Word for the web is not supported.

**Unsigned software.** Windows cannot confirm the publisher. Download only from MasseysLab/CleanupSuiteForWord. A matching hash checks file integrity, not publisher identity. Never disable Defender, SmartScreen or Word macro protection.

### Install or update

1. Save your work and close all Word windows.
2. Scan the downloaded installer with Microsoft Defender. In PowerShell, run the following command (adjust the path if needed) and compare all 64 characters with the Setup hash below:
   ```powershell
   Get-FileHash "$env:USERPROFILE\Downloads\CleanupSuiteForWord-Setup.exe" -Algorithm SHA256
   ```
3. Stop if the hash differs, a threat is reported, or your organization blocks installation. If it is only a SmartScreen reputation warning and you trust the verified file, **More info > Run anyway** is the one-time option if offered. [Detailed steps and safety limits](https://github.com/MasseysLab/CleanupSuiteForWord/blob/v0.9.4/docs/Unsigned_Installation_Guide.md).
4. Run Setup and choose **Install** for a new installation or **Update** for 0.9.3. Use **Repair/Reinstall** only if needed. Setup installs for your Windows account and keeps the three newest template backups.
5. Reopen Word and open a document. Choose **Home > Cleanup Tools > CleanupSuite**. Try Preview on a copy before applying. If you manually added a shortcut in an older version, remove only that personal shortcut in **Customize Ribbon** if you see two buttons.

**Manual alternative:** verify and scan [CleanupSuite.dotm](https://github.com/MasseysLab/CleanupSuiteForWord/releases/download/v0.9.4/CleanupSuite.dotm) instead. With Word closed, back up the old template outside Startup. Only if permitted and after verification, use the downloaded file's **Properties > Unblock > Apply** if shown. Copy it to `%APPDATA%\Microsoft\Word\STARTUP`. Do not change your Trust Center settings.

### What changed

- The template supplies its own Home ribbon button. The Unicode Cleaner previews seven types locally, checks the original scope again, and groups changes into one Undo. Soft hyphens become visible hyphens. Preserve meaningful joiners with Custom.
- Capitalization repair better handles headings, acronyms and mixed-case brands. The launcher remembers the starting document, and Preview can explain findings without a highlight.
- MetaDataSuite identifies the selected target, reports extraction failures and checks package structure and XML before replacing a closed file. Open documents remain view-only for group rebuilding.
- A revised manual covers all 20 tools. Use copies for structural, privacy and review cleanup: not every operation is reversible.

### SHA-256

- **CleanupSuiteForWord-Setup.exe:** `0fc8b3923cf3db92da9e74821824ad8c793fc5820c919507b6736935765b2fb2`
- **CleanupSuite.dotm:** `91adcfb8e05eee77eaf15e864ef49efa05583ffc3b645bbffbec1e474bc03d98`
- **CleanupSuite_User_Manual_v0.9.4.pdf:** `e270be1838f6425e265098df6073cb2908f2c3e174b5c20c0fa3c2746967f0cf`

### Recovery

Close Word. Use **Uninstall** to remove the add-in. To roll back, copy your desired backup from `%LOCALAPPDATA%\MasseysLab\CleanupSuiteForWord\Backups` to Word Startup as `CleanupSuite.dotm`, or use the [previous 0.9.3 release](https://github.com/MasseysLab/CleanupSuiteForWord/releases/tag/v0.9.3-beta-vba-final). Keep only one template in Startup. A template backup cannot undo document changes.
