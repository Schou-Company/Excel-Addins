Attribute VB_Name = "changeLog"

'todo List:
'DONE 30/09/2025   - validation for excise or weee values
'DONE 30/09/2025   - validation for detail type
'DONE 30/09/2025   - subtype/definition validation for new subtypes
'DONE 02/10/2025   - if build in batteries or portable batteries selected in subtype, number of batteries, chemistry, IEC is mandatory
'DONE 30/09/2025   - definition value must be empty if there is no definition requirement
'DONE 01/10/2025   - battery value even if there is no battery selected flagged as an error
'DONE 01/10/2025   - validation for excise type
'DONE 01/10/2025   - validation can handle the NS values as well as the dependent-dropdown-friendly values
'DONE 01/10/2025   - csv creation now can handle NS values as well as the dependent-dropdown-friendly values
'DONE 03/10/2025   - dropdowns for subtype, definition, chemistry and iec are now only warnings not stops. this allows custom values, but validation still warns.
'DONE 03/10/2025   - validation for chemistry, iec added
'DONE 03/10/2025   - changed the quick quide area to more dynamic. adding or removing lines there is adjusting the format ranges
'DONE 06/10/2025   - fixed a small bug for freezing the view
'DONE 13/10/2025   - added a new validation to check if the battery details are empty when it is not a battery that is selected
'DONE 14/10/2025   - removed IEC60086 - this is not valid
'DONE 15/10/2025   - refined the duplicate lines check to handle battery duplicates also
'DONE 24/10/2025   - Fixed a breaking bug at csv creation. the field name was the translated field name and not the netsuite field name.
'DONE 20/11/2025   - Updated support tables
'DONE 26/11/2025   - Added LR1130 IEC
'DONE 02/01/2026   - Added CR2 & CR2430 IEC
'DONE 28/05/2026   - Updated version check and updater batch file
'DONE 14/10/2026   - Added jysk data formatting and updated references from netsuite to the translation tables
'DONE 14/10/2026   - Ribbon split into Data Transform and Tools groups. GitHub links replaced with the SharePoint folder and ns.support@schou.com e-mails. Version check and installer download fixed
'DONE 27/10/2026   - JYSK material translation table now covers every material in the JYSK packaging options list
'DONE 27/10/2026   - JYSK Handling unit lines: Measure is divided by quantity_per_master_carton from the NetSuite item master list (saved search 4136), which the user is now asked to export
'DONE 30/10/2026   - Info window: Download installer now downloads the installer for all add-ins (INSTALL_excel_addins.bat) to Downloads and offers to start it
'DONE 30/10/2026   - Fixed: the Info window crashed Excel. version.txt and the installer are now read with Workbooks.Open, as Workbooks.OpenText crashes Excel on SharePoint addresses
'DONE 30/10/2026   - Version increase to test the update check and the Download installer button
'DONE 06/11/2026   - JYSK formatting also reads the Schou pack data export (recognised by its headers): Kolli - DK lines are divided by the Colli size of the row, # counts as empty, and the cut-off Fraction type is matched to the start of the material names
'DONE 06/11/2026   - Fixed: Create CSV turned measures with 3-4 decimals into 1000-10000 times larger values (e.g. 23,325 g became 23325)
'
'
'
'
'
'
'
'
'
