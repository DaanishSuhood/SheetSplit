# SheetSplit

Splits an Excel workbook into separate files, in one AutoHotkey v2 script, `SheetSplit.ahk`: one file per tab, or
one sheet cut into blocks of rows with the header repeated on each. It drives a hidden Excel over COM.

## Build

- Run `SheetSplit.ahk` with AutoHotkey v2 to test it. `.\publish.ps1` builds `artifacts\publish\SheetSplit.exe` and
  `artifacts\installer\SheetSplit-Setup-<version>.exe` (Inno Setup 6, `installer\SheetSplit.iss`), then writes
  `artifacts\SHA256SUMS.txt`. `-SkipInstaller` builds only the exe.
- The version is set once, in `AppVersion := "x.y.z"` at the top of the script. The `;@Ahk2Exe-Let` line directly
  under it stamps the exe, and `publish.ps1` fails if the two disagree. Keep them next to each other.
- Commits for a release are titled `SheetSplit x.y.z: <what changed>`.

## Releases and updates

The updater reads `releases/latest`, so every release needs: tag `v<version>` matching `AppVersion`, published
(not a draft or pre-release), with `SheetSplit.exe`, `SheetSplit-Setup-<version>.exe` and `SHA256SUMS.txt` listing
both. An update whose file isn't in the sums is refused. Never change the installer's `AppId`: upgrades and the
app use it to find the install.

The `Updates` section at the end of the script is ported from SnagDL and is identical in MergeTool, SheetSplit and
CSVSweep. Only `UpdBusyWith`, `UpdLock` and `UpdStatus` are written per app. Port changes to it across all four
repos.

## Decisions to keep

- `SheetSplit.exe` embeds the AutoHotkey interpreter (GPLv2). `THIRD-PARTY-NOTICES.txt` (the notice plus the
  GPLv2 text) is in the repo root and the installer copies it beside `LICENSE.txt`. Keep both; the app's own
  code stays MIT. Attach the file to every release too: it is the portable exe's only copy, and the
  About box points to it.
- **The source workbook is never changed.** It is opened read-only (links not updated, an empty password so a
  protected workbook fails instead of prompting in the hidden Excel) and closed without saving. Flattening
  formulas and unhiding tabs happen only in that in-memory copy.
- Row mode flattens the sheet once, before cutting, so formulas that look outside a block keep their original
  values. Flattening uses `PasteSpecial(xlPasteValues)` so text like `00123` stays text, with `Value2 := Value2`
  as the fallback. It goes through the clipboard, which the README warns about.
- Each block starts as a full copy of the sheet, then the rows outside it are deleted. That's what carries column
  widths, frozen panes, page setup, conditional formatting and validation across. It's slower but keep it.
- The preview and the run share one plan function, so what the preview shows is what the run does.
- The tab list is snapshotted before the run (new workbooks shift the indexes). The last row comes from
  `Find("*")` searching backwards, not `UsedRange`, which counts rows that only carry formatting.
- Don't set `Visible := false` on the COM-started Excel: it is already hidden, and with a workbook opened
  afterwards that keeps the process alive after `Quit()`. Closing the window mid-run must still quit Excel.
- Excel won't copy a hidden sheet, so a hidden tab is shown in the in-memory source just before copying.
- Output is always `.xlsx`. Names are made filename-safe: reserved DOS names get a `_` prefix and names are cut to
  100 characters.
- `UpdBusyWith` covers both a split and reading a workbook's tabs, since each holds Excel open.

## Style

Comments and messages are plain and explain why. Line endings are CRLF for `.ahk`. Keep the README's Limitations
in step with behaviour.
