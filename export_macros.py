"""
Export all VBA macros from the Excel add-ins in the subfolders of this folder.
Each add-in folder gets its own ./macros folder, e.g.
packaging_weee_data_roi_file_addin/macros.

Run it manually after changing an .xlam file:

    python export_macros.py                                       (all add-in folders)
    python export_macros.py packaging_weee_data_roi_file_addin    (only the named folder(s))

- Exports every module the way Excel's VBA editor does (.bas, .cls, .frm + .frx).
- Skips worksheet modules that contain no code.
- Replaces the contents of <add-in folder>/macros, so modules you deleted in Excel disappear too.
- If one add-in fails, its macros folder is left unchanged and the others are still exported.
- Excel's "Trust access to the VBA project object model" setting is switched on only
  while the export runs, and is then put back to what it was.

Requires: Windows, Excel, and pywin32 (pip install pywin32).
"""

import shutil
import sys
import tempfile
import winreg
from pathlib import Path

import pythoncom
import win32com.client

ADDINS_ROOT = Path(__file__).resolve().parent
MACROS_FOLDER_NAME = "macros"
WORKBOOK_PATTERNS = ("*.xlam", "*.xlsm")
EXPORT_SUFFIXES = {".bas", ".cls", ".frm", ".frx"}

OFFICE_VERSION = "16.0"
SECURITY_KEY = rf"Software\Microsoft\Office\{OFFICE_VERSION}\Excel\Security"

# VBComponent.Type values
EXTENSIONS = {1: ".bas", 2: ".cls", 3: ".frm", 100: ".cls"}
DOCUMENT_MODULE = 100

MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3


def get_access_vbom():
    """Return the current AccessVBOM value, or None if it isn't set."""
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, SECURITY_KEY) as key:
            return winreg.QueryValueEx(key, "AccessVBOM")[0]
    except FileNotFoundError:
        return None


def set_access_vbom(value):
    """Set AccessVBOM to value, or remove it when value is None."""
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, SECURITY_KEY) as key:
        if value is None:
            try:
                winreg.DeleteValue(key, "AccessVBOM")
            except FileNotFoundError:
                pass
        else:
            winreg.SetValueEx(key, "AccessVBOM", 0, winreg.REG_DWORD, value)


def has_code(component):
    """False for modules that are empty or only contain 'Option Explicit'."""
    code_module = component.CodeModule
    if code_module.CountOfLines == 0:
        return False
    lines = code_module.Lines(1, code_module.CountOfLines).splitlines()
    return any(line.strip() and line.strip() != "Option Explicit" for line in lines)


def export_workbook(excel, workbook_path, out_dir):
    workbook = excel.Workbooks.Open(str(workbook_path), 0, True)  # read-only, no link updates
    try:
        try:
            components = list(workbook.VBProject.VBComponents)
        except Exception:
            raise RuntimeError(
                "Excel refused access to the VBA project. It may be password-protected, "
                "or a company policy may block 'Trust access to the VBA project object model'."
            )

        for component in components:
            if component.Type == DOCUMENT_MODULE and not has_code(component):
                continue
            extension = EXTENSIONS.get(component.Type)
            if extension is None:
                print(f"  skipped {component.Name} (unsupported component type {component.Type})")
                continue
            component.Export(str(out_dir / f"{component.Name}{extension}"))
            print(f"  {component.Name}{extension}")
    finally:
        workbook.Close(False)


def replace_macros_dir(source_dir, macros_dir):
    """Swap the exported files into macros_dir, removing files from modules that no longer exist."""
    macros_dir.mkdir(exist_ok=True)
    for old_file in macros_dir.iterdir():
        if old_file.is_file() and old_file.suffix.lower() in EXPORT_SUFFIXES:
            old_file.unlink()
    for new_file in source_dir.iterdir():
        shutil.copy2(new_file, macros_dir / new_file.name)


def find_workbooks(addin_dir):
    return sorted({p for pattern in WORKBOOK_PATTERNS for p in addin_dir.glob(pattern)
                   if not p.name.startswith("~$")})


def find_addin_dirs(names):
    """The add-in folders to export: the named ones, or every subfolder that holds a workbook."""
    if names:
        addin_dirs = [ADDINS_ROOT / name for name in names]
        missing = [d.name for d in addin_dirs if not find_workbooks(d)]
        if missing:
            raise RuntimeError(f"No .xlam or .xlsm file found in: {', '.join(missing)}")
        return addin_dirs
    return [d for d in sorted(ADDINS_ROOT.iterdir()) if d.is_dir() and find_workbooks(d)]


def export_addin_dir(excel, addin_dir):
    """Export every workbook in addin_dir into its macros folder. Returns True on success."""
    macros_dir = addin_dir / MACROS_FOLDER_NAME
    print(f"\n{addin_dir.name}")
    try:
        with tempfile.TemporaryDirectory() as temp:
            temp_dir = Path(temp)
            for workbook_path in find_workbooks(addin_dir):
                print(f" Exporting {workbook_path.name}")
                export_workbook(excel, workbook_path, temp_dir)
            replace_macros_dir(temp_dir, macros_dir)
    except Exception as error:
        print(f" ERROR: {error}")
        print(f" {macros_dir} was not changed.")
        return False
    print(f" Done. Macros exported to {macros_dir}")
    return True


def main():
    try:
        addin_dirs = find_addin_dirs(sys.argv[1:])
    except RuntimeError as error:
        print(error)
        return 1
    if not addin_dirs:
        print(f"No subfolder of {ADDINS_ROOT} contains an .xlam or .xlsm file")
        return 1

    previous_access = get_access_vbom()
    set_access_vbom(1)
    excel = None
    failed = []
    try:
        pythoncom.CoInitialize()
        # DispatchEx starts a separate hidden Excel, so an Excel you have open is not touched
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE  # never run the macros

        for addin_dir in addin_dirs:
            if not export_addin_dir(excel, addin_dir):
                failed.append(addin_dir.name)
    finally:
        if excel is not None:
            excel.Quit()
            excel = None
        pythoncom.CoUninitialize()
        set_access_vbom(previous_access)

    if failed:
        print(f"\nFinished with errors in: {', '.join(failed)}")
        return 1
    print(f"\nAll done: {len(addin_dirs)} add-in folder(s) exported.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
