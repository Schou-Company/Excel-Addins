# Packaging ROI Data Processor

A Microsoft Excel add-in (XLAM) that transforms NetSuite export data, a JYSK packaging file or a Schou pack data export, into a user-friendly format for managing packaging request-of-information (ROI) data. This tool helps process and validate product packaging details with proper data validation and formatting.

## Features

### 🔄 Data Transformation
- **Automated Formatting**: Converts raw NetSuite export into a structured Excel table
- **Table Creation**: Creates a formatted table named `roi_data_table` with professional styling
- **Workspace Setup**: Adds 18 rows of whitespace above the data for guidance and instructions

### 📦 JYSK Packaging Data
- **JYSK file import**: Turns a JYSK packaging file or a Schou pack data export into the same `roi_data_table`, on a new `roi_data` sheet, with the same quick guide, dropdowns and formatting. The layout is recognised from the headers
- **Translation tables**: Translates JYSK *Usage* and *Material* values with the tables on the add-in's `jysk_translation` sheet
- **Weight calculation**: Measure = Quantity × Weight, with kg converted to g
- **Grouping**: Identical lines (same item, detail type, subtype, definition and measure unit) are merged and their measures summed
- **Inner Box line**: Adds an `Inner Box` / `NO PACKAGING` line for every item that has no inner box

### 📊 Smart Validation System
- **Dropdown Lists**: Creates cascading dropdown menus for Detail Type → Subtype → Definition
- **Data Validation**: Comprehensive validation rules for:
  - Required fields based on packaging type
  - Numeric validation for measurements and percentages
  - Unit consistency checks (grams for weight measurements)
  - Special handling for "NO PACKAGING" entries
- **Completeness Check**: Ensures each item has all three required detail types (Master Box, Inner Box, Item Packing)

### 📋 Interactive Guidelines
- **Quick Guide**: Embedded instructions directly in the worksheet
- **Column Descriptions**: Detailed explanation of each data field
- **Visual Highlights**: Color-coded important notes and warnings
- **Example References**: Built-in guidance for proper data entry

### 🔍 Validation Reporting
- **Error Detection**: Identifies missing data, incorrect formats, and validation issues
- **Detailed Reports**: Generates a separate "Validation_Report" sheet with line-by-line issues
- **Smart Suggestions**: Provides corrected values for common mistakes (e.g., percentage formatting)

### 🗒️ Automated CSV file creation
- **Excise ID lookup**: Matches the entered values with the NetSuite internal ID-s
- **Automatic naming and saving**: Automatically sets the filename with a timestamp and saves it to the user-selected folder
- **Open URL to upload**: Opens the NetSuite upload template link for easy upload

## Prerequisites

### NetSuite Data Export
Before using this tool, you must export data from NetSuite using the specific saved search:

**Required NetSuite Saved Search**: `[PURCHASING] - Missing item details`
- **URL**: [NetSuite Search Results](https://7046381.app.netsuite.com/app/common/search/searchresults.nl?searchid=2771&whence=)
- **Access**: SCHOU COMPANY A/S NetSuite instance (ID: 7046381)
- **Export Format**: Excel (.xls)

**Pre-filtering Options**:
- You can apply any desired filters in NetSuite before exporting
- Common filters include date ranges, item categories, or specific vendors
- Ensure the export contains all required columns (Item Number, Item Description, Detail Type, etc.)

### JYSK Packaging File (alternative to the NetSuite export)
A JYSK packaging file can be used instead of the NetSuite export. The data sheet (e.g. `Packaging articles`) must have these headers in row 1, in any order:

`Article no.`, `Name`, `Quantity`, `Usage`, `Recycled %`, `Material`, `Weight`, `Weight unit`

### Schou Pack Data Export (alternative to the NetSuite export)
JYSK's packaging data export for Schou (one line per packaging element) can be used as well. The first sheet must have these headers in row 1, in any order (other columns are ignored):

`Article number`, `Article Description`, `Amount of elements (e.g. 4 corner protectors)`, `Handling (Kolli - DK) or sales unit (items) - sales goes home with the customer, handling stays at store.`, `Amount of recycled in the element by weight`, `Fraction type`, `Packaging element in grams`, `Colli size`

### System Requirements
- **Microsoft Excel**: 2010 or later (Windows)
- **VBA Support**: Must be enabled in Excel
- **File Permissions**: Ability to install add-ins in Excel startup folder

## Installation

Install and update the add-in with the installer for all Schou Excel add-ins, `INSTALL_excel_addins.bat`, in the SharePoint folder
[excel_addins](https://schoucompany-my.sharepoint.com/personal/tamhar_schou_com/_layouts/15/onedrive.aspx?id=%2Fpersonal%2Ftamhar_schou_com%2FDocuments%2FPersonal%2FSchou-Codes-and-Files%2Fexcel_addins). The [installation guide](../README.md) has the details.

### Option 1: Installer (Recommended)
1. Download `INSTALL_excel_addins.bat` from the excel_addins SharePoint folder (or click **Download installer** in the add-in's **Info** window, which saves it to your Downloads folder and can start it for you)
2. Close all open Excel instances
3. Run `INSTALL_excel_addins.bat`, type the number of **Packaging WEEE Data ROI** and press Enter, then confirm with `Y`
4. The installer downloads the XLAM file from SharePoint, using your Schou Microsoft 365 login, and copies it to your Excel startup folder

### Option 2: Manual Installation
1. Download the `packaging_weee_data_roi_file.xlam` file from the add-in's SharePoint folder: [packaging_weee_data_roi_file_addin](https://schoucompany-my.sharepoint.com/personal/tamhar_schou_com/_layouts/15/onedrive.aspx?id=%2Fpersonal%2Ftamhar_schou_com%2FDocuments%2FPersonal%2FSchou-Codes-and-Files%2Fexcel_addins%2Fpackaging_weee_data_roi_file_addin)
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
After installation, Excel has a **P-n-E Data Tools** ribbon tab with two groups:
- **Data Transform**: **Format from NetSuite data** and **Format from JYSK data**
- **Tools**: **Data validation**, **Create CSV** and **Info**

### Info Window
The **Info** button lists the add-in's features and its version, and checks SharePoint for a newer version (this takes a second or two). Its buttons:
- **SharePoint**: opens the add-in's SharePoint folder in the browser
- **Bug Report** / **Feature Request**: opens a pre-filled e-mail to ns.support@schou.com
- **Download installer**: downloads `INSTALL_excel_addins.bat` to your Downloads folder and offers to start it. Pick the add-in in it, and close Excel when it asks. If the download fails, the excel_addins SharePoint folder opens instead

## How to Use

### Step 1: Prepare Your Data
1. Log into NetSuite (SCHOU COMPANY A/S instance)
2. Navigate to the saved search: `[PURCHASING] - Missing item details`
3. Apply any desired pre-filters
4. Export the results to Excel format
5. Open the exported file in Microsoft Excel

### Step 2: Transform the Data
1. With your NetSuite export open, click the **Format from NetSuite data** button in the ribbon
2. Confirm the transformation when prompted
3. The tool will:
   - Create a formatted table with your data
   - Add dropdown validation menus
   - Insert guidance instructions above the data
   - Set up freeze panes for easier navigation

### Step 2 (alternative): Transform a JYSK Packaging File
1. Open the JYSK packaging file and select the sheet with the packaging lines (e.g. `Packaging articles`)
2. Click the **Format from JYSK data** button in the ribbon and confirm
3. A message says you will be taken to the NetSuite saved search. Click **OK**: the saved search *POWERBI MANUAL Item master list* (id 4136) opens in your browser. Export it to Excel, save the file, and browse to it in the dialog that opens (it starts in your Downloads folder). Its `quantity_per_master_carton` column is used for the `Handling unit` lines (see Measure below).
4. The tool creates a new `roi_data` sheet (the JYSK sheet is not changed) with the same table, dropdowns, quick guide and freeze panes as **Format from NetSuite data**:

   | roi_data_table column | Filled from the JYSK file |
   |---|---|
   | Item Number | `Article no.` trimmed, uppercased and prefixed with `I` (e.g. `3727094` → `I3727094`) |
   | Item Description | `Name`, trimmed |
   | Excise or WEEE | Always `WEEE Packaging Batteries` |
   | Detail Type | `Usage`, translated with `jysk_usage_translation_table` (type_1) |
   | Subtype | `Material`, translated with `jysk_material_translation_table` (type_2) |
   | Definition | `Material`, translated with `jysk_material_translation_table` (type_3) |
   | Measure | `Quantity` × `Weight` (kg is converted to g). For `Handling unit` lines, divided by the item's `quantity_per_master_carton` from the NetSuite export, since they are per master carton |
   | Measure Unit | `Weight unit` (`kg` becomes `g`) |
   | Recycled Percentage % | `Recycled %` / 100 (an empty value counts as 0) |

5. Lines with the same Item Number, Detail Type, Subtype, Definition and Measure Unit are merged into one line. Their Measure is summed and their Recycled Percentage becomes the weight-weighted average.
6. Every item without an `Inner Box` line gets an extra line with Detail Type `Inner Box` and Subtype `NO PACKAGING`.
7. If a Usage or Material value is missing from the translation tables, the cells stay empty and a message lists the missing values. Add them to the tables on the add-in's `jysk_translation` sheet, or fill the cells by hand. Likewise, if an item is not in the NetSuite export or has no `quantity_per_master_carton` (empty or 0), the Measure of its `Handling unit` lines stays empty and the message lists the item.
8. If a `roi_data` sheet already exists, you are asked (before going to NetSuite) whether to replace it. It is only replaced once the new data is ready.
9. Continue with Step 4 (Data Validation) and Step 5 (Create CSV) as usual.

### Step 2 (alternative): Transform a Schou Pack Data Export
1. Open the Schou pack data file and select its data sheet
2. Click the **Format from JYSK data** button in the ribbon and confirm. The confirmation names the recognised layout (*Schou pack data*). There is no NetSuite step: the export has its own `Colli size` column
3. The `roi_data` sheet is created the same way as for the JYSK packaging file, with these differences:

   | roi_data_table column | Filled from the Schou pack data export |
   |---|---|
   | Item Number | `Article number` prefixed with `I` (e.g. `1071001` → `I1071001`) |
   | Item Description | `Article Description` |
   | Detail Type | `Handling (Kolli - DK) or sales unit (items)...`, translated with `jysk_usage_translation_table`: `Kolli - DK` → `Master Box`, `items` → `Item Packing` |
   | Subtype / Definition | `Fraction type`, translated with `jysk_material_translation_table`. The export cuts the name off at 20 characters (e.g. `PE-LD (Polyethylene`), so it is matched to the one material whose name starts with it |
   | Measure | `Packaging element in grams` × `Amount of elements`. `Kolli - DK` lines are per carton, so they are divided by the item's `Colli size` |
   | Measure Unit | Always `g` |
   | Recycled Percentage % | `Amount of recycled in the element by weight` / 100 |

4. `#` in the export means an empty value. Numbers such as `8,000` or `0,500` are read with a decimal comma, whatever the regional settings of the PC are.
5. Grouping, the `Inner Box` / `NO PACKAGING` line and the messages about missing translations work as for the JYSK packaging file. A `Kolli - DK` line whose `Colli size` is empty or 0 gets an empty Measure, and the message lists the item.
6. Items that only have `Kolli - DK` lines get no `Item Packing` line, so Data validation lists them as missing `[Item Packing]`. Check whether those items really have no sales packaging.

### Step 3: Enter Your Data
1. Review the **Quick Guide** section (rows 1-19) for detailed instructions
2. Use the dropdown menus in these columns:
   - **Detail Type**: Master Box, Inner Box, or Item Packing
   - **Subtype**: Material type (Plastic, Metal packaging, etc.)
   - **Definition**: Specific material definition (for Plastic, Metal, etc.)
3. Fill in measurements in grams
4. Enter recycled percentages as decimals (0.15 for 15%)

### Step 4: Validate Your Data
1. Click the **Data validation** button in the ribbon
2. Review the generated **Validation_Report** sheet
3. Correct any issues identified in the report
4. Re-run validation until all issues are resolved

### Step 5: Create CSV
1. Click the **Create CSV** button in the ribbon
2. A new data-range is created on a new worksheet
3. User is prompted to select a save location
4. After saving, user is notified
5. After the notification, NetSuite site for uploading the file opens.

## Important Notes

### Data Entry Rules
- **All Items Must Have Three Detail Types**: Each product must have entries for Master Box, Inner Box, and Item Packing
- **Weight Calculations**: Master and inner packaging weights must relate to 1 piece of product
  - Example: If total master box weighs 1000g and contains 10 products, register 100g per product
- **No Packaging Items**: Use "NO PACKAGING" in Subtype column and leave Definition, Measure, and Recycled Percentage empty
- **Decimal Format**: Use comma as decimal separator (European format)
- **Percentages**: Enter as decimals (0.25 for 25%)

## Troubleshooting

### Common Issues
- **"Table not found" error**: Ensure you've run **Format from NetSuite data** or **Format from JYSK data** first
- **Dropdowns not working**: Check that the hidden dropdown_tables sheet exists
- **Validation errors**: Review the Validation_Report sheet for specific issues
- **Ribbon not visible**: Restart Excel or check if the XLAM file is properly installed
- **"Could not check for updates" in the Info window**: Make sure you are signed into Excel with your Schou account and have access to the SharePoint folder
- **"does not look like a JYSK packaging file or a Schou pack data export"**: Select the sheet that has the headers listed under Prerequisites in row 1 before clicking **Format from JYSK data**. The message names the closest layout and its missing headers
- **Empty Detail Type / Subtype after the JYSK import**: The JYSK Usage or Material value is not in the translation tables on the add-in's `jysk_translation` sheet. For the Schou pack data export, the cut-off `Fraction type` may also match the start of more than one material; the message says so

### Maintaining the JYSK Translation Tables
The translations are stored on the hidden `jysk_translation` sheet of the add-in:
- `jysk_usage_translation_table`: `Usage` → `type_1` (Detail Type, e.g. `Handling unit` → `Master Box`, or `Kolli - DK` → `Master Box` for the Schou pack data export)
- `jysk_material_translation_table`: `Material` → `type_2` (Subtype) and `type_3` (Definition, empty when the subtype has no definition)

Values must match the dropdown values (e.g. `Plastic` / `PLASTIC_04 - LDPE`). Matching ignores case and extra spaces. If a value is listed twice, the first row is used.

### Support
For technical issues, contact your IT administrator or the development team.

## File Structure
```
├── packaging_weee_data_roi_file.xlam          # Main Excel add-in file
├── version.txt                                # File for version control
├── README.md                                  # This documentation
└── macros/                                    # VBA code exported from the add-in (for review only)
    ├── ThisWorkbook.cls                       # Ribbon callbacks, table formatting, CSV creation
    ├── jyskFormatting.bas                     # JYSK packaging file and Schou pack data import
    ├── validationChecks.bas                   # Data validation
    ├── versionCheck.bas                       # Version check, SharePoint folder and support e-mail links
    ├── changeLog.bas                          # Change log
    └── frmInfo.frm / frmInfo.frx              # Info dialog
```
