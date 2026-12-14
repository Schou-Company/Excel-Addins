# Excel Image Insertion Macros

This README describes three VBA macros for inserting images into Excel worksheets from URLs. All three support images hosted on a NetSuite instance and share the same URL-detection logic (`/core/media/` path segment) and column-based workflow. They differ in *how* the image ends up on the sheet — pick the one that matches your compatibility needs.

---

## Installation

Install and update the add-in with the installer for all Schou Excel add-ins, `INSTALL_excel_addins.bat`, in the SharePoint folder
[excel_addins](https://schoucompany-my.sharepoint.com/personal/tamhar_schou_com/_layouts/15/onedrive.aspx?id=%2Fpersonal%2Ftamhar_schou_com%2FDocuments%2FPersonal%2FSchou-Codes-and-Files%2Fexcel_addins). The [installation guide](../README.md) has the details.

### Option 1: Installer (Recommended)
1. Download `INSTALL_excel_addins.bat` from the excel_addins SharePoint folder (or click **Download installer** in the add-in's **Info** window, which saves it to your Downloads folder and can start it for you)
2. Close all open Excel instances
3. Run `INSTALL_excel_addins.bat`, type the number of **URL to Image** and press Enter, then confirm with `Y`
4. The installer downloads the XLAM file from SharePoint, using your Schou Microsoft 365 login, and copies it to your Excel startup folder. It also removes the old `url_to_img_macro_v2.xlam` if it is there

### Option 2: Manual Installation
1. Download the `url_to_img_macro.xlam` file from the add-in's SharePoint folder: [url_to_image_excel_addin](https://schoucompany-my.sharepoint.com/personal/tamhar_schou_com/_layouts/15/onedrive.aspx?id=%2Fpersonal%2Ftamhar_schou_com%2FDocuments%2FPersonal%2FSchou-Codes-and-Files%2Fexcel_addins%2Furl_to_image_excel_addin)
2. Close all open Excel instances
3. Copy it to your Excel startup folder:
   ```
   %AppData%\Microsoft\Excel\XLSTART\
   ```
   **Full path example**: 
   ```
   C:\Users\[YourUsername]\AppData\Roaming\Microsoft\Excel\XLSTART\
   ```
4. Restart Excel

### Verification
After installation, Excel has an **NS Image Tools** ribbon tab with buttons for the three image insertion macros in the **Macros** group, and an **Info** button in the **Add-in** group.

### Info Window
The **Info** button lists the add-in's features and its version, and checks SharePoint for a newer version (this takes a second or two). Its buttons:
- **SharePoint**: opens the add-in's SharePoint folder in the browser
- **Bug Report** / **Feature Request**: opens a pre-filled e-mail to ns.support@schou.com
- **Download installer**: downloads `INSTALL_excel_addins.bat` to your Downloads folder and offers to start it. Pick the add-in in it, and close Excel when it asks. If the download fails, the excel_addins SharePoint folder opens instead

---

## 1. `InsertImageFromURL` (In-Cell Method)

### Overview
Inserts each image using Excel's native "Place in Cell" feature (`Range.InsertPictureInCell`). The image becomes the cell's actual value — not a floating object — so it truly lives inside the cell and resizes/moves with it.

### Features
- Detects and formats URLs containing the `/core/media/` path segment.
- Supports both full and partial NetSuite-hosted paths.
- Passes the URL straight to Excel — no temporary files, no manual download step.
- Sets row height and column width, and center-aligns the column both horizontally and vertically.
- Overwrites the URL text with the image automatically (no separate clear step needed).
- Reports a summary message box if any rows fail (e.g. "8 image(s) inserted, 2 failed").
- Temporarily disables screen updates and auto-calculation for speed.

### Usage
1. Select the column containing the image URLs.
2. Run the macro `InsertImageFromURL` via the Ribbon.
3. Images are fetched and embedded directly into their cells.

### Requirements
- **Excel for Microsoft 365 (kept up to date) or Excel 2024+.** Not available in Excel 2016/2019/2021.
- Feature rollout also depends on Microsoft 365 *update channel* — Semi-Annual Enterprise Channel installs may lag months behind Current Channel, so two people can both have "Microsoft 365" and still see different results.
- Recipients on an unsupported version/platform (older Excel, some Mac/web builds, non-Excel apps like Google Sheets) will see a blank cell instead of the image — the file isn't broken, their Excel just doesn't recognize the data type.
- Internet access to fetch the images.

### When to use it
Best default when you know everyone opening the file is on a current Microsoft 365 or Excel 2024+ install — cleanest layout, images stay anchored exactly to their cell.

---

## 2. `InsertImageAsFloatingShape` (Legacy Download Method)

### Overview
Downloads each image to a temporary file, inserts it as a floating picture `Shape` sized and centered over the target cell, then deletes the temporary file. This is the original download method, kept available for compatibility.

### Features
- Downloads images from URLs containing the `/core/media/` path segment (same detection logic as above).
- Resizes images to fit within the cell (max 160px height, 180px width) while preserving aspect ratio, and centers them over the cell.
- Clears the URL text from the cell after the picture is placed.
- Works on **every** Excel version and platform — no dependency on "Place in Cell" support.
- Temporarily disables screen updates and auto-calculation for speed.

### Usage
1. Select the column containing the image URLs.
2. Run the macro `InsertImageAsFloatingShape` via the Ribbon.
3. Images are downloaded and placed as pictures positioned over their corresponding cells.

### Requirements
- Any version of Excel that supports VBA (no "Place in Cell" dependency).
- Internet access to fetch the images.

### When to use it
Use this for customers/recipients who can't see images from `InsertImageFromURL` — e.g. they're on Excel 2016/2019/2021, an older Microsoft 365 build, or another platform where "Place in Cell" isn't supported yet. The trade-off: because the picture floats over the cell rather than being the cell's value, it can drift slightly out of alignment after a row/column resize, sort, or filter.

---

## 3. `URLPictureInsert` (Formula Method)

### Overview
Transforms valid URLs into Excel's `=IMAGE()` formula for dynamic, web-rendered images.

### Features
- Converts links into formulas like `=IMAGE("<URL>")`.
- Supports both full and relative paths from NetSuite.
- Automatically saves the workbook in `.xlsx` format (required for the `IMAGE()` function) and removes the old file.
- Formats selected column width and row height.
- Aligns images using cell properties (horizontal/vertical centering, no wrap, no merge).

### Usage
1. Select the column with URLs.
2. Run the macro `URLPictureInsert`.
3. The workbook is saved as `.xlsx`, and `=IMAGE()` formulas replace the URLs.

### Requirements
- **Excel for Microsoft 365.** `=IMAGE()` is a dynamic array function tied to Microsoft 365 and is not available in perpetual-license Excel (2019/2021/2024) at all.
- Internet access to fetch the images.

### When to use it
Useful when you want the image to stay "live" (re-fetches if the URL's content changes) and don't mind the formula sitting in the cell. Same visibility caveat as the in-cell method — recipients without a supported Microsoft 365 build will see an error instead of the image.

---

## Choosing a Method

| Situation | Recommended macro |
|---|---|
| Everyone opening the file has current Microsoft 365 / Excel 2024+ | `InsertImageFromURL` |
| File will be shared with customers on older Excel, Mac, or unknown versions | `InsertImageAsFloatingShape` |
| You want the image formula to stay dynamic/live in the cell | `URLPictureInsert` |

---

## Error Handling
- All three macros display a message box if image retrieval, insertion, or saving fails.
- `InsertImageFromURL` additionally reports a success/failure count if any rows couldn't be inserted, with a note about version requirements.
- All macros automatically restore `Application.Calculation` and `Application.ScreenUpdating` to their normal state, even on error.

## Customization
- Change `BASE_URL` and `MEDIA_PATH_SEGMENT`/`CORE_MEDIA_PATH` in `FormatImageURL` and `ProcessImageURL` if your media URLs differ.
- `InsertImageAsFloatingShape`: adjust `MAX_HEIGHT`/`MAX_WIDTH` to change how large images are allowed to grow inside a cell.
- `URLPictureInsert`: adjust `DEFAULT_ROW_HEIGHT`/`DEFAULT_COLUMN_WIDTH` to change layout.

## Notes
- `InsertImageFromURL` and `URLPictureInsert` both rely on newer Excel-only features and will not display for every recipient — check recipients' Excel version/update channel before relying on either for external sharing.
- `InsertImageAsFloatingShape` is the safest choice for maximum compatibility (including exporting to PDF and sharing externally), at the cost of the image not being perfectly locked to the cell.

---

All three macros embed visual content directly alongside textual data, improving readability and presentation for reporting and cataloguing tasks.