# Schou Excel Add-ins

| Add-in | Ribbon tab | What it does | Folder |
|---|---|---|---|
| **GRS and Claims Tools** | GRS and Claims Tools | Splits the missing GRS export per vendor, and transforms JYSK and Action claim reports | [grs_and_claims_tools_addin](grs_and_claims_tools_addin/README.md) |
| **Packaging WEEE Data ROI** | P-n-E Data Tools | Formats NetSuite or JYSK packaging data into the ROI table, validates it and creates the CSV for NetSuite | [packaging_weee_data_roi_file_addin](packaging_weee_data_roi_file_addin/README.md) |
| **Report Compiler** | Afgift Reporting | Builds the recycling report pivot, and the Jem og Fix and South Africa report formats | [report_compiler_excel_addin](report_compiler_excel_addin/README.md) |
| **URL to Image** | NS Image Tools | Inserts the images of NetSuite image links into the sheet | [url_to_image_excel_addin](url_to_image_excel_addin/README.md) |

Each add-in's README describes its features.

## Installing or Updating

All add-ins are installed and updated with one installer, `INSTALL_excel_addins.bat`, in the SharePoint folder
[excel_addins](https://schoucompany-my.sharepoint.com/personal/tamhar_schou_com/_layouts/15/onedrive.aspx?id=%2Fpersonal%2Ftamhar_schou_com%2FDocuments%2FPersonal%2FSchou-Codes-and-Files%2Fexcel_addins).

1. Download `INSTALL_excel_addins.bat` from the SharePoint folder (or click **Download installer** in any add-in's **Info** window, which saves it to your Downloads folder and can start it for you)
2. Close all open Excel instances
3. Run `INSTALL_excel_addins.bat`. It lists the add-ins, and marks the ones you already have with `[installed]`:
   ```
   Which add-ins do you want to install or update?

     1. GRS and Claims Tools  [installed]
     2. Packaging WEEE Data ROI
     3. Report Compiler
     4. URL to Image

     A. All of them
     Q. Quit

   Your choice: 1 3
   ```
4. Type the numbers of the add-ins you want, separated by spaces or commas (`1 3`, or `A` for all of them), press Enter, and confirm with `Y`
5. For each add-in, the installer downloads the `.xlam` file from SharePoint, using your Schou Microsoft 365 login, and copies it to your Excel startup folder. Excel opens briefly in the background for every download, so this can take a minute per add-in.
6. A summary shows which add-ins were installed. Start Excel to use them.

Notes:
- If Excel is still running, the installer asks you to close it first, because Excel locks the add-ins it has open.
- Updating works the same way: pick the add-in again and the installer replaces the old file.
- Old versions with an earlier file name are removed, so Excel doesn't load them twice (`missing_grs_vendor_list.xlam`, `url_to_img_macro_v2.xlam`).
- If a download fails, check that you are signed into Excel with your Schou account and have access to the SharePoint folder.

### Manual Installation
1. Download the add-in's `.xlam` file from its folder in the SharePoint folder
2. Close all open Excel instances
3. Copy it to your Excel startup folder:
   ```
   %AppData%\Microsoft\Excel\XLSTART\
   ```
4. Restart Excel

## Version and Updates

Every add-in has an **Info** button on its ribbon tab. The Info window shows the add-in's features and version, and checks SharePoint for a newer version (this takes a second or two). Its buttons:
- **Download installer**: downloads `INSTALL_excel_addins.bat` to your Downloads folder and offers to start it. Pick the add-in in it, and close Excel when it asks. If the download fails, the excel_addins SharePoint folder opens instead
- **SharePoint**: opens the add-in's own SharePoint folder
- **Bug Report** / **Feature Request**: opens a pre-filled e-mail to ns.support@schou.com, with the add-in and its version in the subject

## For Maintainers

### Source and Distribution
The source lives in the GitHub repository [Schou-Company/Excel-Addins](https://github.com/Schou-Company/Excel-Addins). Users don't need access to it: the installer and the Info window download from the SharePoint folder above. `publish.ps1` copies the release files from a clone of the repository to that folder (through OneDrive):

- `INSTALL_excel_addins.bat` and this `README.md`
- for each add-in: its `.xlam`, `README.md` and `version.txt`

Everything else (the `macros` folders, `export_macros.py`, `publish.ps1`) is only in the repository.

### Releasing a New Version
1. Change the add-in in your clone of the repository and save it
2. Raise `LOCAL_VERSION` in the add-in's `versionCheck` module, and write the same number in the add-in folder's `version.txt`. The Info window says a newer version is available when they differ, so users with an older add-in see it as soon as the new `version.txt` is on SharePoint.
3. Packaging WEEE Data ROI only: add a line to the `changeLog` module
4. Export the macros: `python export_macros.py <add-in folder>` (see below)
5. Commit and push
6. Publish to SharePoint:
   ```
   powershell -ExecutionPolicy Bypass -File publish.ps1 <add-in folder>     (or without a folder name, for all add-ins)
   ```
   Add `-WhatIf` to see what would be copied first. Before copying anything, the script checks that `version.txt` matches `LOCAL_VERSION`, that the macros were exported after the `.xlam` was saved, that the files are committed, and that the version isn't lower than the published one. If a check fails, nothing is published (`-Force` overrides the last three). It copies `version.txt` last, so users are only told about the update once the new `.xlam` is in place. The SharePoint folder is found through OneDrive; give another folder with `-Destination`.

### Adding an Add-in
1. Create its folder in the repository, with the `.xlam` file and a `version.txt`
2. In the installer, add an `ADDIN_<n>` block (menu name, folder, file name, and an earlier file name to remove, if any) and raise `ADDIN_COUNT`
3. For the Info window: copy `versionCheck.bas` and `frmInfo.frm` / `frmInfo.frx` from another add-in's `macros` folder and import them. In `versionCheck`, set `LOCAL_VERSION`, the folder in `SP_FOLDER_PATH`, `INSTALLER_CHOICE` (the add-in's name in the installer menu) and the e-mail subject. In `frmInfo`, set the caption and the feature list. Add an **Info** button to the ribbon that calls `frmInfo.Show`.

### Exporting the Macros
The VBA code of every add-in is also kept as plain text in its `macros` folder, so changes can be read and compared outside Excel. After changing an add-in, run:

```
python export_macros.py <add-in folder>     (or without a folder name, for all add-ins)
```

The script opens the add-ins in a hidden Excel instance and exports every module, replacing what was in `macros` before. While it runs, it briefly turns on Excel's *Trust access to the VBA project object model* setting, then puts it back. You need Excel and `pywin32` (`pip install pywin32`).
