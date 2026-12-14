@ECHO OFF
SETLOCAL EnableDelayedExpansion

REM |--------------------------------------------------------------------------------------------------------------------
REM | Purpose:  Let the user pick one or more Schou Excel add-ins, download them from SharePoint and install them
REM |           to XLSTART
REM |
REM | SharePoint is read through a hidden Excel instance, so the user's Office / Microsoft 365 sign-in is used.
REM | (Plain web downloads from SharePoint Online are rejected with 403 Forbidden.)
REM |
REM | To add an add-in: add an ADDIN_<n> block below and raise ADDIN_COUNT.
REM |--------------------------------------------------------------------------------------------------------------------

SET "SHAREPOINT_ROOT=https://schoucompany-my.sharepoint.com/personal/tamhar_schou_com/Documents/Personal/Schou-Codes-and-Files/excel_addins"
SET "DEST_DIR=%AppData%\Microsoft\Excel\XLSTART"

REM Per add-in: menu name, SharePoint folder, file name, and an earlier file name that is removed on install (or empty)
SET "ADDIN_1_NAME=GRS and Claims Tools - For GRS and claims data collection, and for generating the Schou GRS Report Template"
SET "ADDIN_1_FOLDER=grs_and_claims_tools_addin"
SET "ADDIN_1_FILE=grs_and_claims_tools.xlam"
SET "ADDIN_1_OLD=missing_grs_vendor_list.xlam"

SET "ADDIN_2_NAME=Packaging WEEE Data ROI - data collection and upload to NetSuite"
SET "ADDIN_2_FOLDER=packaging_weee_data_roi_file_addin"
SET "ADDIN_2_FILE=packaging_weee_data_roi_file.xlam"
SET "ADDIN_2_OLD="

SET "ADDIN_3_NAME=Report Compiler - For excise and packaging reports, and for generating the Schou Report Template"
SET "ADDIN_3_FOLDER=report_compiler_excel_addin"
SET "ADDIN_3_FILE=report_compiler.xlam"
SET "ADDIN_3_OLD="

SET "ADDIN_4_NAME=URL to Image - Converts a URL to an image in Excel"
SET "ADDIN_4_FOLDER=url_to_image_excel_addin"
SET "ADDIN_4_FILE=url_to_img_macro.xlam"
SET "ADDIN_4_OLD=url_to_img_macro_v2.xlam"

SET "ADDIN_COUNT=4"

REM -- Menu -------------------------------------------------------------------------------------------------------------
:MENU
CLS
ECHO =====================================================
ECHO  Schou Excel Add-ins - Installer
ECHO =====================================================
ECHO.
ECHO Which add-ins do you want to install or update?
ECHO.
FOR /L %%N IN (1,1,%ADDIN_COUNT%) DO (
    SET "MARK="
    IF EXIST "%DEST_DIR%\!ADDIN_%%N_FILE!" SET "MARK=  [installed]"
    ECHO   %%N. !ADDIN_%%N_NAME!!MARK!
)
ECHO.
ECHO   A. All of them
ECHO   Q. Quit
ECHO.
ECHO Type one or more numbers separated by spaces or commas, e.g. 1 3, then press Enter.
SET "CHOICES="
SET /P "CHOICES=Your choice: "
IF NOT DEFINED CHOICES GOTO MENU
IF /I "!CHOICES!"=="Q" EXIT /B 0

FOR /L %%N IN (1,1,%ADDIN_COUNT%) DO SET "SEL_%%N="
SET "INVALID="
FOR %%C IN (!CHOICES!) DO (
    SET "VALID="
    IF /I "%%C"=="A" (
        SET "VALID=1"
        FOR /L %%N IN (1,1,%ADDIN_COUNT%) DO SET "SEL_%%N=1"
    )
    FOR /L %%N IN (1,1,%ADDIN_COUNT%) DO (
        IF "%%C"=="%%N" (
            SET "VALID=1"
            SET "SEL_%%N=1"
        )
    )
    IF NOT DEFINED VALID SET "INVALID=!INVALID! %%C"
)

IF DEFINED INVALID (
    ECHO.
    ECHO Not a valid choice:!INVALID!
    PAUSE
    GOTO MENU
)

SET "SELECTED_COUNT=0"
ECHO.
ECHO You picked:
FOR /L %%N IN (1,1,%ADDIN_COUNT%) DO (
    IF DEFINED SEL_%%N (
        SET /A SELECTED_COUNT+=1
        ECHO   - !ADDIN_%%N_NAME!
    )
)
IF !SELECTED_COUNT! EQU 0 GOTO MENU
ECHO.
CHOICE /C YN /M "Install these add-ins"
IF ERRORLEVEL 2 GOTO MENU

REM -- Excel must be closed, or the add-ins it has open can't be replaced ---------------------------------------------
:CHECK_EXCEL
TASKLIST /FI "IMAGENAME eq EXCEL.EXE" 2>NUL | FIND /I "EXCEL.EXE" >NUL
IF NOT ERRORLEVEL 1 (
    ECHO.
    ECHO ##################################################
    ECHO Excel is running. Save your work and close Excel completely.
    ECHO ##################################################
    CHOICE /C RC /M "Press R to check again, or C to continue anyway"
    IF ERRORLEVEL 2 GOTO INSTALL_SELECTED
    GOTO CHECK_EXCEL
)

REM -- Install --------------------------------------------------------------------------------------------------------
:INSTALL_SELECTED
IF NOT EXIST "%DEST_DIR%" (
    ECHO Creating destination directory: %DEST_DIR%
    MKDIR "%DEST_DIR%" 2>NUL
    IF NOT EXIST "%DEST_DIR%" (
        ECHO ERROR: Failed to create destination directory.
        PAUSE
        EXIT /B 1
    )
)

SET "FAILED_COUNT=0"
FOR /L %%N IN (1,1,%ADDIN_COUNT%) DO (
    IF DEFINED SEL_%%N (
        CALL :INSTALL %%N
        IF !ERRORLEVEL! NEQ 0 SET /A FAILED_COUNT+=1
    )
)

REM -- Summary --------------------------------------------------------------------------------------------------------
ECHO.
ECHO =====================================================
ECHO  Summary
ECHO =====================================================
FOR /L %%N IN (1,1,%ADDIN_COUNT%) DO (
    IF DEFINED SEL_%%N ECHO   !ADDIN_%%N_NAME!: !RESULT_%%N!
)
ECHO.
IF !FAILED_COUNT! EQU 0 (
    ECHO Installation complete. Start Excel to use the add-ins.
) ELSE (
    ECHO !FAILED_COUNT! add-in^(s^) could not be installed. Please check:
    ECHO   - Your internet connection
    ECHO   - That you are signed into Excel with your Schou account
    ECHO   - That you have access to the shared add-in folder on SharePoint
    ECHO   - That Excel is closed
)
ECHO.
PAUSE
EXIT /B !FAILED_COUNT!

REM -- Downloads and installs add-in number %1. Sets RESULT_<n>, and ERRORLEVEL 1 when it failed. --------------------
:INSTALL
SET "N=%~1"
SET "NAME=!ADDIN_%N%_NAME!"
SET "OLD=!ADDIN_%N%_OLD!"
SET "SHAREPOINT_URL=%SHAREPOINT_ROOT%/!ADDIN_%N%_FOLDER!/!ADDIN_%N%_FILE!"
SET "DEST_FILE=%DEST_DIR%\!ADDIN_%N%_FILE!"
SET "TEMP_FILE=%TEMP%\!ADDIN_%N%_FILE!"

ECHO.
ECHO -----------------------------------------------------
ECHO  !NAME!
ECHO -----------------------------------------------------

REM Remove any leftover file from an earlier run
IF EXIST "!TEMP_FILE!" DEL /F /Q "!TEMP_FILE!"

ECHO Downloading from SharePoint...
ECHO (Excel opens briefly in the background - this can take up to a minute)
powershell -NoProfile -Command ^
    "$code = 1; $xl = $null; try { $xl = New-Object -ComObject Excel.Application; $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 3; $wb = $xl.Workbooks.Open($env:SHAREPOINT_URL, 0, $true); $wb.SaveCopyAs($env:TEMP_FILE); $wb.Close($false); $code = 0 } catch { Write-Host ('      ' + $_.Exception.Message) } finally { if ($xl) { $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) } }; exit $code"
IF !ERRORLEVEL! NEQ 0 (
    ECHO ERROR: Could not download the add-in from SharePoint.
    SET "RESULT_%N%=FAILED - could not download it from SharePoint"
    EXIT /B 1
)

REM Verify the downloaded file is not empty
SET "SIZE=0"
IF EXIST "!TEMP_FILE!" FOR %%F IN ("!TEMP_FILE!") DO SET "SIZE=%%~zF"
IF !SIZE! EQU 0 (
    ECHO ERROR: The downloaded file is missing or empty.
    IF EXIST "!TEMP_FILE!" DEL /F /Q "!TEMP_FILE!"
    SET "RESULT_%N%=FAILED - the downloaded file is empty"
    EXIT /B 1
)
ECHO       Download succeeded.

ECHO Copying add-in to Excel startup folder...
COPY /Y "!TEMP_FILE!" "!DEST_FILE!" >NUL 2>&1
SET "SIZE=0"
IF EXIST "!DEST_FILE!" FOR %%F IN ("!DEST_FILE!") DO SET "SIZE=%%~zF"
FOR %%F IN ("!TEMP_FILE!") DO SET "TEMP_SIZE=%%~zF"
IF NOT "!SIZE!"=="!TEMP_SIZE!" (
    ECHO ERROR: Could not copy the add-in to !DEST_FILE!
    ECHO        Perhaps Excel is still running? Close it and run this installer again.
    DEL /F /Q "!TEMP_FILE!"
    SET "RESULT_%N%=FAILED - could not copy it to the Excel startup folder - is Excel closed?"
    EXIT /B 1
)
DEL /F /Q "!TEMP_FILE!"
SET "RESULT_%N%=installed"

REM Remove the add-in's earlier file, so Excel doesn't load both
IF DEFINED OLD IF EXIST "%DEST_DIR%\!OLD!" (
    DEL /F /Q "%DEST_DIR%\!OLD!" 2>NUL
    IF EXIST "%DEST_DIR%\!OLD!" (
        ECHO WARNING: Could not remove the old add-in: %DEST_DIR%\!OLD!
        ECHO          Delete it by hand, or Excel will load both the old and the new version.
        SET "RESULT_%N%=installed, but the old file !OLD! could not be removed"
    ) ELSE (
        ECHO Removed the old add-in: !OLD!
    )
)

ECHO       Installed: !DEST_FILE!
EXIT /B 0
