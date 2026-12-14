# Excel Report Formatting Macro

This VBA macro automates the process of transforming and formatting data from a worksheet named `SUPPLYRecyclingreportingResult` into a new Pivot Table report on a newly created worksheet named `PivotSheet`.

## Features

- Adds a new worksheet named `PivotSheet`.
- Converts the data in `SUPPLYRecyclingreportingResult` into a structured Excel Table.
- Creates and configures a Pivot Table from the data.
- Sets Pivot Table fields, layouts, and properties.
- Adds slicers for easy filtering by:
  - Sold-to country
  - Customer exclusive
  - Detail type
  - Subtype
  - Definition
  - Battery chemistry
- Applies formatting to number columns.
- Ensures subtotal fields are disabled for cleaner reports.
- Prompts the user before execution and displays a custom form (`SaveForm`) at the end.

## Installation

Install and update the add-in with the installer for all Schou Excel add-ins, `INSTALL_excel_addins.bat`, in the SharePoint folder
[excel_addins](https://schoucompany-my.sharepoint.com/personal/tamhar_schou_com/_layouts/15/onedrive.aspx?id=%2Fpersonal%2Ftamhar_schou_com%2FDocuments%2FPersonal%2FSchou-Codes-and-Files%2Fexcel_addins). The [installation guide](../README.md) has the details.

### Option 1: Installer (Recommended)
1. Download `INSTALL_excel_addins.bat` from the excel_addins SharePoint folder (or click **Download installer** in the add-in's **Info** window, which saves it to your Downloads folder and can start it for you)
2. Close all open Excel instances
3. Run `INSTALL_excel_addins.bat`, type the number of **Report Compiler** and press Enter, then confirm with `Y`
4. The installer downloads the XLAM file from SharePoint, using your Schou Microsoft 365 login, and copies it to your Excel startup folder

### Option 2: Manual Installation
1. Download the `report_compiler.xlam` file from the add-in's SharePoint folder: [report_compiler_excel_addin](https://schoucompany-my.sharepoint.com/personal/tamhar_schou_com/_layouts/15/onedrive.aspx?id=%2Fpersonal%2Ftamhar_schou_com%2FDocuments%2FPersonal%2FSchou-Codes-and-Files%2Fexcel_addins%2Freport_compiler_excel_addin)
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
After installation, you should see a new ribbon element/button in Excel for the report compiler tools.

### Info Window
The **Info** button lists the add-in's features and its version, and checks SharePoint for a newer version (this takes a second or two). Its buttons:
- **SharePoint**: opens the add-in's SharePoint folder in the browser
- **Bug Report** / **Feature Request**: opens a pre-filled e-mail to ns.support@schou.com
- **Download installer**: downloads `INSTALL_excel_addins.bat` to your Downloads folder and offers to start it. Pick the add-in in it, and close Excel when it asks. If the download fails, the excel_addins SharePoint folder opens instead

## How to Use

1. Open the Excel workbook containing the `SUPPLYRecyclingreportingResult` sheet.
2. Run the macro using the custom Ribbon button linked to the `ReportFormatting` subroutine.
3. Confirm the action in the pop-up dialog.
4. After processing, a new `PivotSheet` will appear with a fully formatted Pivot Table and slicers.

## Prerequisites

- A worksheet named `SUPPLYRecyclingreportingResult` must exist.
- A reference to the Ribbon control (if invoked through a custom Ribbon).
- A UserForm named `SaveForm` must be available in the VBA project.

## File Outputs

- `PivotSheet`: A new worksheet with the Pivot Table and slicers.

## Notes

- The macro uses `On Error Resume Next`, so silent failures might occur if certain assumptions are not met (e.g., missing fields).
- It assumes specific field names exist in the source sheet. Adjust field names in the macro if they differ.
- The macro applies comma-style formatting to certain columns (`F`, `G`, `I`).

## Error Handling

If an error occurs during macro execution, a message box displays the error description.

---

For best results, ensure your source sheet matches the expected structure and field names.

