# GRS and Claims Tools – Excel Add-in

This Excel add-in collects two kinds of data formatting:

- **GRS** – takes a NetSuite export of items with missing GRS data and splits it into one workbook per vendor, ready to send to the vendors.
- **Claims** – transforms claim sheets from certain customers according to each customer's rules. Available for: **JYSK** and **Action**.

It adds a **GRS and Claims Tools** tab to the Excel ribbon. Every feature has its own group, and every button label starts with the feature it belongs to, so it is always clear which one you are running:

| Group | Button | What it does |
|---|---|---|
| GRS Vendor Data | **GRS: Create Vendor Files** | Splits the missing GRS export into one file per vendor |
| Customer Claims | **Claims: JYSK** | Adds the NetSuite vendor and item responsible to a JYSK Claims Settlement Report and creates one sheet per vendor |
| Customer Claims | **Claims: Action** | Adds the NetSuite vendor, sales price and a claim quantity to one sheet of an Action claim report |
| Add-in | **Info** | Shows the add-in's features and version, checks for updates, and links to the installer, SharePoint and support e-mails |

This add-in was earlier called **Missing GRS Vendor List** (`missing_grs_vendor_list.xlam`). The installer removes the old file, so Excel doesn't show both tabs.

## Installation

Install and update the add-in with the installer for all Schou Excel add-ins, `INSTALL_excel_addins.bat`, in the SharePoint folder
[excel_addins](https://schoucompany-my.sharepoint.com/personal/tamhar_schou_com/_layouts/15/onedrive.aspx?id=%2Fpersonal%2Ftamhar_schou_com%2FDocuments%2FPersonal%2FSchou-Codes-and-Files%2Fexcel_addins). The [installation guide](../README.md) has the details.

### Option 1: Installer (Recommended)
1. Download `INSTALL_excel_addins.bat` from the excel_addins SharePoint folder (or click **Download installer** in the add-in's **Info** window, which saves it to your Downloads folder and can start it for you)
2. Close all open Excel instances
3. Run `INSTALL_excel_addins.bat`, type the number of **GRS and Claims Tools** and press Enter, then confirm with `Y`
4. The installer downloads the XLAM file from SharePoint, using your Schou Microsoft 365 login, and copies it to your Excel startup folder. It also removes the old `missing_grs_vendor_list.xlam` if it is there

### Option 2: Manual Installation
1. Download the `grs_and_claims_tools.xlam` file from the add-in's SharePoint folder: [grs_and_claims_tools_addin](https://schoucompany-my.sharepoint.com/personal/tamhar_schou_com/_layouts/15/onedrive.aspx?id=%2Fpersonal%2Ftamhar_schou_com%2FDocuments%2FPersonal%2FSchou-Codes-and-Files%2Fexcel_addins%2Fgrs_and_claims_tools_addin)
2. Close all open Excel instances
3. Copy it to your Excel startup folder:
   ```
   %AppData%\Microsoft\Excel\XLSTART\
   ```
   **Full path example**:
   ```
   C:\Users\[YourUsername]\AppData\Roaming\Microsoft\Excel\XLSTART\
   ```
4. If `missing_grs_vendor_list.xlam` is still in that folder, delete it
5. Restart Excel

### Verification
After installation, you should see a new **GRS and Claims Tools** tab in the Excel ribbon with a **GRS: Create Vendor Files** button in the **GRS Vendor Data** group and **Claims: JYSK** and **Claims: Action** buttons in the **Customer Claims** group, and an **Info** button in the **Add-in** group.

### Info Window
The **Info** button lists the add-in's features and its version, and checks SharePoint for a newer version (this takes a second or two). Its buttons:
- **SharePoint**: opens the add-in's SharePoint folder in the browser
- **Bug Report** / **Feature Request**: opens a pre-filled e-mail to ns.support@schou.com
- **Download installer**: downloads `INSTALL_excel_addins.bat` to your Downloads folder and offers to start it. Pick the add-in in it, and close Excel when it asks. If the download fails, the excel_addins SharePoint folder opens instead

## GRS: Create Vendor Files

### Features

- Formats the exported data on the first sheet as an Excel Table (`grsVendorDataTable`).
- Finds every unique vendor in the `Preferred Vendor` column.
- Creates one worksheet per vendor, containing:
  - The full vendor name in bold in cell `A1`
  - The column headers in row 3
  - That vendor's rows from row 4 down (values and formatting), formatted as a table
  - Auto-fitted column widths
- Asks for a folder and saves each vendor sheet there as its own `.xlsx` workbook.
- Adds a timestamp to every file name, so earlier runs are never overwritten.

### How to Use

1. Export the missing GRS item list from NetSuite and open it in Excel.
2. Go to the **GRS and Claims Tools** tab and click **GRS: Create Vendor Files**.
3. Click **Yes** to confirm.
4. The add-in formats the data and creates one sheet per vendor.
5. Pick the folder where the vendor files should be saved.
6. A message confirms where the files were saved.

### Prerequisites

- The data must be on the **first sheet** of the active workbook.
- The data must start in cell `A1`, with headers in row 1 and no fully empty rows or columns inside it.
- One header must be named exactly `Preferred Vendor`.
- Vendor values should look like `<VendorID> <Vendor Name>` (for example `V1234 Acme Ltd`). The text before the first space becomes the sheet and file name.

### File Outputs

For each vendor, one file is saved in the folder you choose:

```
<VendorID>_<yyyymmddhhnnss>.xlsx
```

Example: `V1234_20261014093015.xlsx`

The source workbook is also changed, but **not saved**. It gets the new table on the first sheet and one extra sheet per vendor. Close it without saving if you want to keep the original export unchanged.

### Notes

- **Every sheet except the first one gets saved as a vendor file.** If the workbook already has other sheets (notes, a pivot, etc.), they will be exported too. Remove them before you run the add-in.
- If a sheet with a vendor's name already exists (for example from an earlier run), it is deleted and recreated.
- Any `/` in the vendor ID is removed from the sheet name. Other characters that Excel doesn't allow in sheet names (`\ : ? * [ ]`) and IDs longer than 31 characters are not handled and will cause an error.
- Rows with an empty `Preferred Vendor` are skipped.
- If you cancel the folder picker, the vendor sheets stay in the source workbook, but no files are saved.

### Error Handling

The add-in shows a message box and stops if:
- the data table can't be created on the first sheet, or
- no `Preferred Vendor` column is found.

For best results, run the add-in on a fresh NetSuite export with only the data sheet in the workbook.

## Claims: JYSK

Takes a JYSK **Claims Settlement Report** and adds the NetSuite data needed to handle the claims per vendor.

### How to Use

1. Open the JYSK Claims Settlement Report in Excel (it must have the sheet **Claims % Report**).
2. Go to the **GRS and Claims Tools** tab and click **Claims: JYSK**.
3. A message says you will be taken to the NetSuite saved search. Click **OK**: the saved search *POWERBI MANUAL Item master list* (id 4136) opens in your browser.
4. Export the search results to Excel in NetSuite and save the file.
5. Back in Excel, browse to the exported file (the dialog starts in your Downloads folder) and click **OK**.
6. After 10–20 seconds a message shows how many claim lines were found in NetSuite and how many sheets were created.

### What it Creates

All sheets are added to the claims workbook. Nothing is saved, so save the workbook yourself.

**Only lines with something to claim are used:** lines where *Cost Covered by Supplier* is 0 or empty are left out of the overview, the vendor sheets and *No vendor*. The message at the end says how many were left out (1,024 of 1,066 in the sample). If every line is 0, a message says there is nothing to claim and no sheets are created.

- **transformed overview** – every claim line from *Claims % Report* (with *Cost Covered by Supplier* above 0) as a table (`tblClaimsOverview`):
  - **Article** (`3600604 Hallway unit TERPET w/mirror white`) is split at the first space into **Item Number** and **Description**, both trimmed. The item number gets an `I` in front: `I3600604`.
  - **NetSuite Preferred Vendor ID** (`VEN/105552`), **NetSuite Preferred Vendor Name** (`Fuzhou Biquan Trading Co., Ltd`) and **Item Responsible** are added after *Manufacturer*, looked up with the item number in the export. ID and name come from the Schou DK preferred vendor, split at the first space.
  - All other columns stay as they are. The *Overall result* line, the units line (Units / % / DKK) and the *Total Cost Covered* box on the right are left out.
- **One sheet per vendor**, named after the vendor ID without `/` (`VEN/105552` → sheet `VEN105552`), in vendor ID order:
  - the vendor in bold, and the report's time period
  - totals for the vendor: claim lines, Total Claims Units, Claims + BOM Value, Cost Covered by JYSK and Cost Covered by Supplier (formulas on the table below, so they follow if you delete lines)
  - the vendor's claim lines as a table, with the same columns as the overview
- **No vendor** – the claim lines without a vendor, with the same layout. These are items that are not in the export at all, or that are in the export but have no preferred vendor.

### How Items are Looked Up

1. `I` + number (e.g. `I3600604`).
2. If that is not in the export: `J` + number (e.g. `J4058850`). These are inactive JYSK items, and their vendors are separate "(J)" vendor records, e.g. `VEN/107551 (J) HANGZHOU JOYCE…`. They get their own vendor sheets. **Item Number** then shows the J number.
3. If neither is found, the line goes to **No vendor**, and **Item Number** shows the I number.

Upper/lower case doesn't matter. When an item is listed more than once in the export, the first line that has a vendor is used.

### Prerequisites

- The active workbook has the sheet **Claims % Report** with a header row containing **Article** (within the first 20 rows). Columns are found by their header names, so their order may change.
- The export must have the columns `sku_reference_schou`, `Preferred Vendor` and `item_responsible` in its header row. `.xls`, `.xlsx` and `.csv` exports all work.
- The saved search must include **all PLC statuses**, including inactive items. Otherwise many claim lines end up on *No vendor*: with only the active PLCs, 700 of 1,066 lines in the sample had no match.

### Notes

- Running it again on the same workbook asks first, then deletes and recreates the sheets of the earlier run: *transformed overview*, *No vendor* and every sheet named `VEN` + digits.
- If the export is already open in Excel, it is used as it is and left open.
- The column used to leave out lines is set by `SKIP_IF_ZERO_HEADER` at the top of the `jyskClaims` module.
- Text columns stay text, so PG `045` and Sub Group `040502` keep their leading zeros. Number columns keep the report's number formats.
- If the wrong file is picked, or a column is missing, a message says what is wrong and the workbook is not changed.

## Claims: Action

Takes one sheet of an Action **claim report** (for example *Q1*) and adds the NetSuite vendor, the sales price and a claim quantity to every line. It creates one transformed sheet, and doesn't split the lines per vendor.

### How to Use

1. Open the Action claim report in Excel.
2. Go to the **GRS and Claims Tools** tab and click **Claims: Action**.
3. A box lists the sheets that can be transformed, for example `1 = Q1`, `2 = Q2`, `3 = Total for året`. Type the number of the sheet and click **OK**. If you are on one of these sheets when you click the button, its number is already filled in.
4. A message says you will be taken to the NetSuite saved search. Click **OK**: the Action saved search (id 14271) opens in your browser. It has fields only the Action claims use, so it is not the same search as for JYSK.
5. Export the search results to Excel in NetSuite and save the file.
6. Back in Excel, browse to the exported file (the dialog starts in your Downloads folder) and click **OK**.
7. A message shows how many lines got a claim quantity, and why the others didn't.

The list shows only visible sheets that have a **Schou Item no.** header with lines below it. Empty sheets (such as Q3 before it is filled), the pivot sheet, hidden sheets and earlier transformed sheets are left out.

### What it Creates

A sheet **`<sheet> transformed`** (for example `Q1 transformed`), right after the picked sheet, with all columns of the picked sheet as a table. Four columns are added after **Schou Item no.**:

| Column | Content |
|---|---|
| **NetSuite Preferred Vendor ID** | `VEN/103116`: the Schou DK preferred vendor, up to the first space |
| **NetSuite Preferred Vendor Name** | `JIANGSU JILONG SPORT AND LEISURE PRODUCTS CO., LTD.`: the rest of the preferred vendor |
| **Sales Price** | `sales_gross_price` from NetSuite, in DKK |
| **Claim Quantity** | See below |

**Only lines with something to claim are used:** lines where *Final invoice sum* is 0 or empty are left out. The message at the end says how many were left out (387 of 467 on Q1 in the sample). If every line is 0, a message says there is nothing to claim and no sheet is created. Negative amounts and error values such as `#N/A` are kept.

Items are looked up with **Schou Item no.** as it is (for example `100124`), without a prefix.

Lines without a claim quantity get a **light orange** fill. That happens when the item is not in the export (including `#N/A` item numbers), when NetSuite has no `sales_gross_price` for it, or when *Final invoice sum* is not a number. The picked sheet itself is not changed, and nothing is saved.

### Claim Quantity

```
Claim Quantity = ROUNDUP( Final invoice sum × 7.46 / (sales_gross_price × 0.85), 0 )
```

*Final invoice sum* is in EUR and `sales_gross_price` in DKK, so the EUR amount is converted with 7.46 first.

The columns, the factor and the rate are set at the top of the `actionClaims` module (*Settings: claim quantity*):

| Setting | Now | Meaning |
|---|---|---|
| `CLAIM_BASIS_HEADER` | `"Final invoice sum"` | Header of the column the quantity is based on (column O in the sample). It is found by its header text; upper/lower case and spaces around it don't matter. |
| `SALES_PRICE_FACTOR` | `0.85` | Factor on `sales_gross_price` |
| `EUR_TO_DKK` | `7.46` | EUR to DKK rate |
| `SKIP_IF_ZERO_HEADER` | `"Final invoice sum"` | Lines where this column is 0 or empty are left out |

To change them: *Alt+F11*, open module `actionClaims` of `grs_and_claims_tools.xlam`, change the value, save the add-in, and run `export_macros.py` (see below).

### Prerequisites

- The sheet has a **Schou Item no.** header and a **Final invoice sum** header in the same header row (within the first 20 rows).
- The export must have the columns `sku_reference_schou`, `Preferred Vendor` and `sales_gross_price` in its header row.

### Notes

- Running it again for the same sheet asks first, then deletes and recreates `<sheet> transformed`. Transformed sheets of other sheets are kept.
- Header texts are copied without spaces before or after them (*Total for året* has ` Final invoice sum` with a leading space).
- Number formats are kept (percentages, `€ #,##0`), and text columns stay text.
- If the wrong file is picked, or a column is missing, a message says what is wrong and the workbook is not changed.

## Adding a Button (for maintainers)

The ribbon is defined in `customUI/customUI14.xml` inside the `.xlam` (edit it with the Office RibbonX Editor, or any zip tool). Keep to these rules so users can always tell the features apart:

- **One group per feature**: `GRS Vendor Data`, `Customer Claims`, and so on.
- **Button labels start with the feature**: `GRS: …`, `Claims: <Customer>`.
- **IDs follow the same pattern**: groups `grpGrs`, `grpClaims`; buttons `btnGrs…`, `btnClaims<Customer>`.
- Set `screentip` to the button label, and use `supertip` to say what the button does and what input it expects.
- The **Add-in** group (`grpAddIn`) with the **Info** button (`btnAddInInfo`) stays the last group on the tab.

The **Customer Claims** group has a commented-out example button for the next customer. Point `onAction` at a `ThisWorkbook.<macro>` that takes `control As IRibbonControl`, and keep the actual work in its own module (like `jyskClaims` and `actionClaims`), so `ThisWorkbook` only holds the short button callbacks. Code that more claims buttons need (the saved search message, reading the NetSuite export, writing tables, column widths) is in `claimsShared`. Each customer has its own NetSuite saved search link there (`SAVED_SEARCH_URL_JYSK`, `SAVED_SEARCH_URL_ACTION`), so each search can have the fields that customer needs: add one for a new customer and pass it to `AskForItemExport` and `ReadItemExport`.

## Exporting the Macros (for maintainers)

The VBA code is also kept as plain text files in the `macros` folder, so changes can be read and compared outside Excel. After you change `grs_and_claims_tools.xlam`, run:

```
python export_macros.py grs_and_claims_tools_addin
```

The script opens the add-in in a hidden Excel instance and exports every module into `macros`, replacing what was there before. While it runs, it briefly turns on Excel's *Trust access to the VBA project object model* setting, then puts it back. You need Excel and `pywin32` (`pip install pywin32`).
